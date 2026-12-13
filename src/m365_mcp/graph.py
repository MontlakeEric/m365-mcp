"""A small Microsoft Graph client on top of httpx.

It does the few things every module needs and nothing more:

- adds the bearer token (from a callable, so this file knows nothing about MSAL)
- asks for immutable ids, so event ids match the ones the Microsoft 365
  connector returns and don't change when an item moves between folders
- follows ``@odata.nextLink`` paging
- retries throttling (429) and temporary outages (503, 504), honouring
  ``Retry-After``, and network errors (timeouts, dropped connections) on
  requests that are safe to repeat, all within an overall deadline per call;
  each retry is logged at INFO with only the method, attempt and status or
  error type (no URL, no query string)
- turns Graph's error body into a :class:`GraphError` whose message can go
  straight back to Claude

Tokens and request headers are never logged or put in error messages.
"""

import email.utils
import logging
import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, datetime
from typing import Any

import httpx

from m365_mcp import __version__

log = logging.getLogger(__name__)

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"

TokenProvider = Callable[[], str]

# Statuses where Graph tells us to try again later. Graph hasn't processed the
# request in these cases, so they're safe to retry even for POST.
RETRY_STATUSES = frozenset({429, 503, 504})

# One call, retries included, ends within this many seconds (the MCP client is
# waiting), and a retry isn't started with less than MIN_ATTEMPT_SECONDS left.
DEFAULT_DEADLINE = 45.0
MIN_ATTEMPT_SECONDS = 5.0


class GraphError(Exception):
    """A request to Graph failed. ``str(error)`` is suitable to show Claude."""

    def __init__(
        self,
        message: str,
        *,
        status: int | None = None,
        code: str | None = None,
        request_id: str | None = None,
    ) -> None:
        self.message = message
        self.status = status
        self.code = code
        self.request_id = request_id
        super().__init__(str(self))

    def __str__(self) -> str:
        parts = ["Microsoft Graph"]
        if self.status is not None:
            parts.append(f"returned {self.status}")
        if self.code:
            parts.append(self.code)
        text = " ".join(parts) + f": {self.message}"
        if self.request_id:
            text += f" (request-id {self.request_id})"
        return text


@dataclass(frozen=True)
class Collection:
    """Items gathered across pages, and whether we stopped before the end."""

    items: list[dict[str, Any]]
    truncated: bool


class GraphClient:
    def __init__(
        self,
        token_provider: TokenProvider,
        *,
        prefer_time_zone: str | None = None,
        base_url: str = GRAPH_BASE_URL,
        max_attempts: int = 4,
        max_retry_wait: float = 30.0,
        timeout: float = 30.0,
        deadline: float = DEFAULT_DEADLINE,
        http: httpx.Client | None = None,
        sleep: Callable[[float], None] = time.sleep,
        clock: Callable[[], float] = time.monotonic,
    ) -> None:
        """
        Args:
            token_provider: returns a current access token for each request.
            prefer_time_zone: if set, Graph returns event start/end times in
                this zone instead of UTC (the ``Prefer: outlook.timezone`` header).
            max_attempts: total tries per request, including the first.
            max_retry_wait: if Graph asks us to wait longer than this, give up
                instead of blocking the tool call.
            timeout: the most one attempt may take.
            deadline: the most one call may take, retries and waits included.
                Each attempt's timeout is cut to the time left, and no retry
                (or Retry-After wait) starts that wouldn't leave
                MIN_ATTEMPT_SECONDS for the attempt.
            http, sleep, clock: injectable for tests.
        """
        self._token_provider = token_provider
        self._base_url = base_url.rstrip("/")
        self._max_attempts = max_attempts
        self._max_retry_wait = max_retry_wait
        self._sleep = sleep
        self._clock = clock
        self._deadline = deadline
        self._owns_http = http is None
        self._http = http or httpx.Client(timeout=timeout)
        self._timeout = timeout

        prefer = ['IdType="ImmutableId"']
        if prefer_time_zone:
            prefer.append(f'outlook.timezone="{prefer_time_zone}"')
        self._prefer = ", ".join(prefer)

    def close(self) -> None:
        if self._owns_http:
            self._http.close()

    def with_time_zone(self, time_zone: str) -> "GraphClient":
        """A client that asks Graph for times in ``time_zone``, sharing this one's connection.

        Closing the returned client leaves the shared connection open; close
        this one to close it.
        """
        return GraphClient(
            self._token_provider,
            prefer_time_zone=time_zone,
            base_url=self._base_url,
            max_attempts=self._max_attempts,
            max_retry_wait=self._max_retry_wait,
            timeout=self._timeout,
            deadline=self._deadline,
            http=self._http,
            sleep=self._sleep,
            clock=self._clock,
        )

    def __enter__(self) -> "GraphClient":
        return self

    def __exit__(self, *exc_info: object) -> None:
        self.close()

    # -- public methods ---------------------------------------------------

    def get(self, path: str, params: dict[str, str] | None = None) -> dict[str, Any]:
        return self._request("GET", self._url(path), params=params)

    def get_all(
        self,
        path: str,
        params: dict[str, str] | None = None,
        *,
        max_items: int | None = None,
        max_pages: int = 20,
    ) -> Collection:
        """GET a collection, following ``@odata.nextLink`` until done or a limit is hit."""
        items: list[dict[str, Any]] = []
        url: str | None = self._url(path)
        pages = 0
        while url:
            page = self._request("GET", url, params=params)
            items.extend(page.get("value", []))
            pages += 1
            # The next link already carries the query string (including any
            # $skip token), so the original params must not be sent again.
            url = page.get("@odata.nextLink")
            params = None
            if url and not url.startswith(self._base_url + "/"):
                # Never send the token anywhere but Graph.
                raise GraphError(f"unexpected nextLink outside {self._base_url}")
            if max_items is not None and len(items) >= max_items:
                return Collection(items[:max_items], truncated=len(items) > max_items or bool(url))
            if url and pages >= max_pages:
                return Collection(items, truncated=True)
        return Collection(items, truncated=False)

    def post(self, path: str, body: dict[str, Any], *, idempotent: bool = False) -> dict[str, Any]:
        """POST. Pass ``idempotent=True`` only if repeating it is harmless (for
        example, an event with a ``transactionId``); then network errors are
        retried too."""
        return self._request("POST", self._url(path), json=body, retry_network=idempotent)

    def patch(self, path: str, body: dict[str, Any]) -> dict[str, Any]:
        return self._request("PATCH", self._url(path), json=body)

    def delete(self, path: str) -> None:
        self._request("DELETE", self._url(path))

    # -- internals --------------------------------------------------------

    def _url(self, path: str) -> str:
        if not path.startswith("/"):
            raise ValueError(f"Graph path must start with '/': {path!r}")
        return self._base_url + path

    def _headers(self) -> dict[str, str]:
        return {
            "Authorization": f"Bearer {self._token_provider()}",
            "Prefer": self._prefer,
            "Accept": "application/json",
            "User-Agent": f"m365-mcp/{__version__}",
        }

    def _request(
        self,
        method: str,
        url: str,
        *,
        params: dict[str, str] | None = None,
        json: dict[str, Any] | None = None,
        retry_network: bool | None = None,
    ) -> dict[str, Any]:
        if retry_network is None:
            # GET, PATCH with the same body, and DELETE are safe to repeat.
            retry_network = method != "POST"

        started = self._clock()
        give_up_at = started + self._deadline
        for attempt in range(1, self._max_attempts + 1):
            # Each attempt gets only the time left, so the whole call ends by the deadline.
            timeout = max(0.0, min(self._timeout, give_up_at - self._clock()))
            try:
                response = self._http.request(
                    method,
                    url,
                    params=params,
                    json=json,
                    headers=self._headers(),
                    timeout=timeout,
                )
            except httpx.TransportError as exc:
                reason = exc.__class__.__name__
                message = f"network error: {reason}: {exc}"
                if not retry_network:
                    raise GraphError(message) from exc
                if self._can_retry(attempt, _backoff(attempt), give_up_at):
                    self._log_retry(method, attempt, reason, _backoff(attempt))
                    continue
                raise GraphError(self._give_up(method, attempt, reason, started, message)) from exc

            log.debug("%s %s -> %s", method, _path(url), response.status_code)
            if response.status_code in RETRY_STATUSES:
                wait = _retry_after(response)
                if wait is None:  # not `or`: a Retry-After of 0 means "retry now"
                    wait = _backoff(attempt)
                if wait <= self._max_retry_wait and self._can_retry(attempt, wait, give_up_at):
                    self._log_retry(method, attempt, str(response.status_code), wait)
                    continue
                error = _error_from(response)
                error.message = self._give_up(
                    method, attempt, str(response.status_code), started, error.message
                )
                raise error
            if response.is_error:
                raise _error_from(response)
            if response.status_code == 204 or not response.content:
                return {}
            return response.json()

        raise AssertionError("unreachable")  # pragma: no cover

    def _can_retry(self, attempt: int, wait: float, give_up_at: float) -> bool:
        """Another attempt is left, and the wait plus a useful attempt fit before the deadline."""
        return (
            attempt < self._max_attempts
            and self._clock() + wait + MIN_ATTEMPT_SECONDS <= give_up_at
        )

    def _give_up(self, method: str, attempt: int, reason: str, started: float, message: str) -> str:
        elapsed = self._clock() - started
        log.warning(
            "Graph %s gave up after %d attempt(s) in %.0fs (%s)", method, attempt, elapsed, reason
        )
        return (
            f"{message}. Microsoft Graph is having trouble right now (gave up after {attempt} "
            f"attempt(s) in {elapsed:.0f}s); try again shortly."
        )

    def _log_retry(self, method: str, attempt: int, reason: str, wait: float) -> None:
        # Never the URL: paths hold event ids and queries hold search text.
        log.info(
            "Graph %s attempt %d of %d failed (%s); retrying in %.1fs",
            method,
            attempt,
            self._max_attempts,
            reason,
            wait,
        )
        self._sleep(wait)


def _backoff(attempt: int) -> float:
    return float(2 ** (attempt - 1))  # 1s, 2s, 4s ...


def _retry_after(response: httpx.Response) -> float | None:
    """Seconds to wait from a Retry-After header (seconds or an HTTP date)."""
    value = response.headers.get("Retry-After")
    if not value:
        return None
    try:
        return max(0.0, float(value))
    except ValueError:
        pass
    try:
        when = email.utils.parsedate_to_datetime(value)
    except (TypeError, ValueError):
        return None
    return max(0.0, (when - datetime.now(UTC)).total_seconds())


def _error_from(response: httpx.Response) -> GraphError:
    # Graph errors look like:
    # {"error": {"code": "...", "message": "...",
    #            "innerError": {"request-id": "...", "date": "..."}}}
    code = None
    message = response.reason_phrase or "request failed"
    request_id = response.headers.get("request-id")
    try:
        data = response.json()
    except ValueError:
        data = None
    error = data.get("error", {}) if isinstance(data, dict) else None
    if isinstance(error, dict):
        code = error.get("code") or None
        message = error.get("message") or message
        inner = error.get("innerError")
        if isinstance(inner, dict):
            request_id = inner.get("request-id") or request_id
    elif response.text:
        message = response.text[:500]
    return GraphError(message, status=response.status_code, code=code, request_id=request_id)


def _path(url: str) -> str:
    """The URL without its query string, for logs (queries can hold event text)."""
    return url.split("?", 1)[0]
