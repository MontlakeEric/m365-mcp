"""Local settings: loading and validating ``settings.local.toml``.

Everything personal (tenant and client ids, defaults, the invite allowlist)
lives in a TOML file that git ignores. ``settings.example.toml`` in the repo
shows the shape with placeholder values.

This module validates only the shared sections (``auth``, ``modules`` and
``paths``). Each module validates its own section (``[calendar]`` and so on)
through :meth:`Settings.module_settings`, so adding a module never means
editing this file.
"""

import os
import re
import tomllib
from pathlib import Path
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, ValidationError, field_validator

SETTINGS_ENV_VAR = "M365_MCP_SETTINGS"
DEFAULT_SETTINGS_FILE = "settings.local.toml"

# Outside AppData on purpose: the Claude desktop app is packaged (MSIX), and
# files its child processes write under %APPDATA% or %LOCALAPPDATA% can be
# redirected into the app's private copy, where `m365-mcp login` run from a
# normal terminal would never see them. Path.home() is %USERPROFILE% on Windows.
DEFAULT_TOKEN_CACHE = Path.home() / ".m365-mcp" / "token_cache.bin"

_GUID = re.compile(r"^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$")
_MODULE_NAME = re.compile(r"^[a-z][a-z0-9_]*$")


class SettingsError(Exception):
    """The settings file is missing, unreadable or invalid."""


class _Section(BaseModel):
    # Unknown keys are errors, so a typo like `defualt_categories` is reported
    # instead of silently ignored.
    model_config = ConfigDict(extra="forbid", frozen=True)


class AuthSettings(_Section):
    tenant_id: str = Field(
        min_length=1, description="Directory (tenant) id, or the tenant's domain name."
    )
    client_id: str = Field(description="Application (client) id of the Entra app registration.")

    @field_validator("client_id")
    @classmethod
    def _client_id_is_guid(cls, value: str) -> str:
        if not _GUID.match(value):
            raise ValueError("must be a GUID like 00000000-0000-0000-0000-000000000000")
        return value


class ModulesSettings(_Section):
    enabled: list[str] = Field(default_factory=lambda: ["calendar"])

    @field_validator("enabled")
    @classmethod
    def _valid_names(cls, value: list[str]) -> list[str]:
        for name in value:
            if not _MODULE_NAME.match(name):
                raise ValueError(f"{name!r} is not a valid module name")
        if len(set(value)) != len(value):
            raise ValueError("lists a module more than once")
        return value


class PathsSettings(_Section):
    token_cache: Path = DEFAULT_TOKEN_CACHE


class Settings(BaseModel):
    """The shared settings, plus the raw tables that belong to modules."""

    # Top-level tables other than the shared ones belong to modules. They're
    # kept as raw dicts here and validated by the module that owns them.
    model_config = ConfigDict(extra="allow", frozen=True)

    auth: AuthSettings
    modules: ModulesSettings = ModulesSettings()
    paths: PathsSettings = PathsSettings()
    source: Path = Field(exclude=True, description="The file these settings came from.")

    def module_settings[T: BaseModel](self, name: str, model: type[T]) -> T:
        """Validate the ``[name]`` table with ``model``; a missing table counts as empty."""
        raw = (self.model_extra or {}).get(name, {})
        if not isinstance(raw, dict):
            raise SettingsError(f"{self.source}: [{name}] must be a table")
        try:
            return model.model_validate(raw)
        except ValidationError as exc:
            raise SettingsError(_describe(exc, self.source, prefix=f"{name}.")) from exc


def find_settings_file(cwd: Path | None = None) -> Path:
    """Where to read settings from: $M365_MCP_SETTINGS, else ./settings.local.toml."""
    from_env = os.environ.get(SETTINGS_ENV_VAR)
    if from_env:
        return Path(from_env).expanduser()
    return (cwd or Path.cwd()) / DEFAULT_SETTINGS_FILE


def settings_file_source() -> str:
    """How :func:`find_settings_file` chose the file, for the startup log."""
    if os.environ.get(SETTINGS_ENV_VAR):
        return f"from {SETTINGS_ENV_VAR}"
    return "from the current directory (M365_MCP_SETTINGS is not set)"


def load_settings(path: Path | None = None) -> Settings:
    """Read and validate the settings file. Raises SettingsError with a readable message."""
    path = path or find_settings_file()
    try:
        with path.open("rb") as file:
            raw = tomllib.load(file)
    except FileNotFoundError:
        raise SettingsError(
            f"Settings file not found: {path}. Copy settings.example.toml to "
            f"{DEFAULT_SETTINGS_FILE} and fill it in, or set {SETTINGS_ENV_VAR} "
            "to the file's full path."
        ) from None
    except tomllib.TOMLDecodeError as exc:
        raise SettingsError(f"{path}: not valid TOML: {exc}") from exc
    except OSError as exc:
        raise SettingsError(f"{path}: can't read the file: {exc}") from exc

    _resolve_relative_paths(raw, base_dir=path.parent)
    try:
        return Settings.model_validate({**raw, "source": path})
    except ValidationError as exc:
        raise SettingsError(_describe(exc, path)) from exc


def _resolve_relative_paths(raw: dict[str, Any], base_dir: Path) -> None:
    """Expand ~ and %VARS% in [paths], and make relative paths relative to the settings file."""
    paths = raw.get("paths")
    if not isinstance(paths, dict):
        return
    for key, value in paths.items():
        if isinstance(value, str):
            expanded = Path(os.path.expandvars(value)).expanduser()
            paths[key] = expanded if expanded.is_absolute() else base_dir / expanded


def _describe(exc: ValidationError, path: Path, prefix: str = "") -> str:
    """Turn a pydantic error into one line per problem, naming the dotted key."""
    lines = [f"{path}: invalid settings:"]
    for error in exc.errors():
        # An error about a whole table (e.g. duplicate invitees) has an empty
        # location, so name the table itself.
        key = (prefix + ".".join(str(part) for part in error["loc"])).rstrip(".") or "settings"
        # Pydantic prefixes our own ValueError messages with "Value error, ".
        message = error["msg"].removeprefix("Value error, ")
        lines.append(f"  {key}: {message}")
    return "\n".join(lines)
