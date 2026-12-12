from pathlib import Path

import pytest

from m365_mcp.modules.calendar.settings import CalendarSettings, load_calendar_settings
from m365_mcp.settings import SettingsError, load_settings

REPO_ROOT = Path(__file__).resolve().parents[2]

BASE = """
[auth]
tenant_id = "contoso.example"
client_id = "11111111-2222-3333-4444-555555555555"

[calendar]
time_zone = "America/New_York"
"""


def calendar(tmp_path: Path, extra: str = "") -> CalendarSettings:
    path = tmp_path / "settings.local.toml"
    path.write_text(BASE + extra, encoding="utf-8")
    return load_calendar_settings(load_settings(path))


def test_defaults(tmp_path: Path) -> None:
    cal = calendar(tmp_path)
    assert cal.time_zone == "America/New_York"
    assert cal.default_categories == []
    assert cal.default_reminder_minutes == 15
    assert cal.body.template == '<div style="font-size:11pt">{lines}</div>'
    assert cal.body.line_separator == "<br>"
    assert cal.invitees == []


def test_example_file(tmp_path: Path) -> None:
    cal = load_calendar_settings(load_settings(REPO_ROOT / "settings.example.toml"))
    assert cal.default_reminder_minutes == 5
    assert [i.email for i in cal.invitees] == ["alex@example.com", "sam@example.com"]
    assert "travel time" in cal.conventions


def test_time_zone_required(tmp_path: Path) -> None:
    path = tmp_path / "s.toml"
    path.write_text(BASE.replace('time_zone = "America/New_York"', ""), encoding="utf-8")
    with pytest.raises(SettingsError, match=r"calendar\.time_zone: Field required"):
        load_calendar_settings(load_settings(path))


@pytest.mark.parametrize("zone", ["Pacific Standard Time", "Mars/Olympus_Mons", ""])
def test_time_zone_must_be_iana(tmp_path: Path, zone: str) -> None:
    path = tmp_path / "s.toml"
    path.write_text(BASE.replace("America/New_York", zone), encoding="utf-8")
    with pytest.raises(SettingsError, match=r"calendar\.time_zone: .*IANA"):
        load_calendar_settings(load_settings(path))


def test_negative_reminder_rejected(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match=r"calendar\.default_reminder_minutes"):
        calendar(tmp_path, "default_reminder_minutes = -5\n")


def test_unknown_key_rejected(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match=r"calendar\.default_reminder: Extra inputs"):
        calendar(tmp_path, "default_reminder = 5\n")


@pytest.mark.parametrize("template", ["<div></div>", "<div>{lines}{lines}</div>"])
def test_body_template_needs_one_placeholder(tmp_path: Path, template: str) -> None:
    with pytest.raises(SettingsError, match=r"calendar\.body\.template: .*exactly once"):
        calendar(tmp_path, f"[calendar.body]\ntemplate = '{template}'\n")


def test_invitees(tmp_path: Path) -> None:
    cal = calendar(
        tmp_path,
        '[[calendar.invitees]]\nname = " Alex Example "\nemail = "alex@example.com"\n',
    )
    assert cal.invitees[0].name == "Alex Example"


def test_invitee_email_checked(tmp_path: Path) -> None:
    with pytest.raises(SettingsError, match=r"calendar\.invitees\.0\.email: .*not an email"):
        calendar(tmp_path, '[[calendar.invitees]]\nname = "Alex"\nemail = "alex.example.com"\n')


@pytest.mark.parametrize(
    ("second_name", "second_email", "field"),
    [
        ("Sam", "ALEX@example.com", "email"),
        ("alex", "sam@example.com", "name"),
    ],
)
def test_invitees_unique_ignoring_case(
    tmp_path: Path, second_name: str, second_email: str, field: str
) -> None:
    extra = (
        '[[calendar.invitees]]\nname = "Alex"\nemail = "alex@example.com"\n'
        f'[[calendar.invitees]]\nname = "{second_name}"\nemail = "{second_email}"\n'
    )
    with pytest.raises(SettingsError, match=rf"\n  calendar: invitees: {field} .* listed twice"):
        calendar(tmp_path, extra)
