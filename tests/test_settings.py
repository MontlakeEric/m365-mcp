from pathlib import Path

import pytest
from pydantic import BaseModel

from m365_mcp.settings import (
    DEFAULT_TOKEN_CACHE,
    SETTINGS_ENV_VAR,
    SettingsError,
    find_settings_file,
    load_settings,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

AUTH = """
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"
"""


def write(tmp_path: Path, text: str) -> Path:
    path = tmp_path / "settings.local.toml"
    path.write_text(text, encoding="utf-8")
    return path


def test_minimal_file_gets_defaults(tmp_path: Path) -> None:
    settings = load_settings(write(tmp_path, AUTH))
    assert settings.auth.tenant_id == "contoso.example"
    assert settings.modules.enabled == ["calendar"]
    assert settings.paths.token_cache == DEFAULT_TOKEN_CACHE
    assert settings.source == tmp_path / "settings.local.toml"


def test_default_token_cache_is_outside_appdata() -> None:
    assert Path.home() / ".m365-mcp" / "token_cache.bin" == DEFAULT_TOKEN_CACHE
    assert "AppData" not in DEFAULT_TOKEN_CACHE.parts


def test_example_file_is_valid() -> None:
    settings = load_settings(REPO_ROOT / "settings.example.toml")
    assert settings.modules.enabled == ["calendar"]


def test_missing_file_explains_how_to_fix(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match="Copy settings.example.toml"):
        load_settings(tmp_path / "nope.toml")


def test_bad_toml(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match="not valid TOML"):
        load_settings(write(tmp_path, "[auth\n"))


def test_missing_auth_names_the_key(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match=r"auth: Field required"):
        load_settings(write(tmp_path, "[modules]\nenabled = []\n"))


def test_client_id_must_be_guid(tmp_path: Path) -> None:
    text = AUTH.replace("11111111-2222-3333-4444-555555555555", "not-a-guid")
    with pytest.raises(SettingsError, match=r"auth\.client_id: .*GUID"):
        load_settings(write(tmp_path, text))


def test_typo_in_shared_section_is_reported(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match=r"modules\.enabeld: Extra inputs"):
        load_settings(write(tmp_path, AUTH + "[modules]\nenabeld = []\n"))


@pytest.mark.parametrize("enabled", ['["Calendar"]', '["calendar", "calendar"]'])
def test_module_names_are_checked(tmp_path: Path, enabled: str) -> None:
    with pytest.raises(SettingsError, match=r"modules\.enabled"):
        load_settings(write(tmp_path, AUTH + f"[modules]\nenabled = {enabled}\n"))


def test_relative_token_cache_is_relative_to_settings_file(tmp_path: Path) -> None:
    text = AUTH + '[paths]\ntoken_cache = "cache/tokens.bin"\n'
    settings = load_settings(write(tmp_path, text))
    assert settings.paths.token_cache == tmp_path / "cache" / "tokens.bin"


def test_token_cache_expands_home(tmp_path: Path) -> None:
    text = AUTH + '[paths]\ntoken_cache = "~/elsewhere/tokens.bin"\n'
    settings = load_settings(write(tmp_path, text))
    assert settings.paths.token_cache == Path.home() / "elsewhere" / "tokens.bin"


def test_env_var_wins(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(SETTINGS_ENV_VAR, str(tmp_path / "custom.toml"))
    assert find_settings_file(cwd=tmp_path / "other") == tmp_path / "custom.toml"


def test_falls_back_to_cwd(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv(SETTINGS_ENV_VAR, raising=False)
    assert find_settings_file(cwd=tmp_path) == tmp_path / "settings.local.toml"


class _Widget(BaseModel):
    size: int = 1


def test_module_section_validated_by_its_model(tmp_path: Path) -> None:
    settings = load_settings(write(tmp_path, AUTH + "[widgets]\nsize = 3\n"))
    assert settings.module_settings("widgets", _Widget).size == 3
    assert settings.module_settings("absent", _Widget).size == 1


def test_module_section_errors_name_the_module(tmp_path: Path) -> None:
    settings = load_settings(write(tmp_path, AUTH + '[widgets]\nsize = "big"\n'))
    with pytest.raises(SettingsError, match=r"widgets\.size: "):
        settings.module_settings("widgets", _Widget)


def test_module_section_must_be_a_table(tmp_path: Path) -> None:
    settings = load_settings(write(tmp_path, 'widgets = "x"\n' + AUTH))
    with pytest.raises(SettingsError, match=r"\[widgets\] must be a table"):
        settings.module_settings("widgets", _Widget)
