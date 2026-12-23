"""
Tests for pace settings and the visible cursor (screen recordings), without Access.

Run with:
    python -m pytest tests/test_pace.py
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from msaccess_ui_pilot import actions as ft  # noqa: E402
from msaccess_ui_pilot import session as fs  # noqa: E402


def test_default_is_test_speed_without_cursor():
    s = fs.FormTestSession("hidden")
    assert s.settings() == {
        "base": {"typing_cps": 100.0, "cursor_seconds": 0.6, "action_pause": 0.0}, "speed": 1.0,
        "effective": {"typing_delay": 0.01, "cursor_seconds": 0.6, "action_pause": 0.0}, "show_cursor": False}


def test_base_setting_then_only_speed():
    s = fs.FormTestSession("front")
    s.configure(typing_cps=10, cursor_seconds=0.6, action_pause=0.8)
    assert s.effective() == {"typing_delay": 0.1, "cursor_seconds": 0.6, "action_pause": 0.8}
    settings = s.configure(speed=0.5)  # half as fast: everything takes twice as long
    assert settings["base"] == {"typing_cps": 10.0, "cursor_seconds": 0.6, "action_pause": 0.8}
    assert settings["effective"] == {"typing_delay": 0.2, "cursor_seconds": 1.2, "action_pause": 1.6}
    s.configure(speed=2)
    assert s.effective() == {"typing_delay": 0.05, "cursor_seconds": 0.3, "action_pause": 0.4}
    s.configure(action_pause=0)  # a pause of 0 stays 0 at any speed
    assert s.effective()["action_pause"] == 0


@pytest.mark.parametrize("kwargs", [
    {"typing_cps": 0}, {"typing_cps": -5}, {"cursor_seconds": -1}, {"action_pause": 11},
    {"speed": 0}, {"speed": 50}, {"typing_cps": "10"}, {"action_pause": True},
    {"typing_cps": 10, "speed": 0},  # one invalid value: nothing changes
])
def test_invalid_values(kwargs):
    s = fs.FormTestSession("front")
    before = s.settings()
    with pytest.raises(ValueError):
        s.configure(**kwargs)
    assert s.settings() == before


def test_show_cursor_needs_the_foreground():
    with pytest.raises(ValueError, match="show_cursor needs Access in the foreground"):
        fs.FormTestSession("hidden").configure(show_cursor=True)
    assert fs.FormTestSession("front").configure(show_cursor=True)["show_cursor"] is True
    assert fs.FormTestSession(None, allow_foreground=True).configure(show_cursor=True)["show_cursor"] is True


def test_start_with_invalid_settings_fails_before_access(monkeypatch):
    monkeypatch.setattr(ft, "_session", None)
    monkeypatch.setattr(fs.FormTestSession, "start", lambda self, path: pytest.fail("Access must not start"))
    with pytest.raises(ValueError, match="show_cursor"):
        ft.cmd_session("start", open_path="x.accdb", show_cursor=True)
    with pytest.raises(ValueError, match="speed"):
        ft.cmd_session("start", open_path="x.accdb", speed=0)


def test_configure_needs_a_session(monkeypatch):
    monkeypatch.setattr(ft, "_session", None)
    with pytest.raises(RuntimeError, match="no form test session"):
        ft.cmd_session("configure", speed=0.5)


def _session(show_cursor=False, **base):
    s = fs.FormTestSession("front")
    s.configure(**base)
    s.show_cursor = show_cursor
    return s


def test_pause_and_typing_delay(monkeypatch):
    slept = []
    monkeypatch.setattr(ft.time, "sleep", slept.append)
    ft._pause(_session(action_pause=0.7))
    ft._pause(_session())  # test speed: no pause at all
    assert slept == [0.7]
    assert ft._typing_delay(_session(typing_cps=5)) == 0.2
    assert ft._typing_delay(object()) == 0.01  # sessions without settings (test doubles)


def _in_front(monkeypatch, is_own: bool) -> None:
    monkeypatch.setattr(fs.FormTestSession, "foreground", lambda self: {"is_own": is_own})


def test_cursor_moves_only_with_show_cursor(monkeypatch):
    moved = []
    _in_front(monkeypatch, True)
    monkeypatch.setattr(ft.w32, "client_to_screen", lambda hwnd, x, y: (x + 1000, y + 500))
    monkeypatch.setattr(ft.w32, "window_center", lambda hwnd: (77, 88))
    monkeypatch.setattr(ft.w32, "move_cursor", lambda x, y, seconds: moved.append((x, y, seconds)))
    ft._cursor_to(_session(), 1, 10, 20)
    assert moved == []
    ft._cursor_to(_session(show_cursor=True, cursor_seconds=0.8), 1, 10, 20)
    ft._cursor_to(_session(show_cursor=True), 2)
    assert moved == [(1010, 520, 0.8), (77, 88, 0.6)]


def test_cursor_does_not_move_while_access_is_not_in_front(monkeypatch):
    moved = []
    _in_front(monkeypatch, False)
    monkeypatch.setattr(ft.w32, "move_cursor", lambda x, y, seconds: moved.append((x, y)))
    ft._cursor_to(_session(), 1, 10, 20)  # without show_cursor the foreground does not matter
    with pytest.raises(ft._NotInFront, match="lost the foreground"):
        ft._cursor_to(_session(show_cursor=True), 1, 10, 20)
    assert moved == []


def test_cursor_guard(monkeypatch):
    monkeypatch.setattr(ft, "_result", lambda session, form=None, **extra: {"form": form, **extra})
    _in_front(monkeypatch, False)
    assert ft._cursor_guard(_session(), "frmA") is None
    assert ft._cursor_guard(_session(show_cursor=True), "frmA") == {"form": "frmA",
                                                                   "error": ft.CURSOR_NOT_IN_FRONT}
    _in_front(monkeypatch, True)
    assert ft._cursor_guard(_session(show_cursor=True), "frmA") is None


def test_click_sends_nothing_while_access_is_not_in_front(monkeypatch):
    s = _session(show_cursor=True)
    s.app = object()  # running
    _in_front(monkeypatch, False)
    monkeypatch.setattr(ft, "_session", s)
    monkeypatch.setattr(ft, "_dialog_guard", lambda session, form: None)
    monkeypatch.setattr(ft, "_result", lambda session, form=None, **extra: extra)
    monkeypatch.setattr(ft, "_call", lambda *a, **k: pytest.fail("no COM call, no input"))
    monkeypatch.setattr(ft.w32, "post_click", lambda *a, **k: pytest.fail("no click"))
    assert ft.cmd_click("frmA", "txtA") == {"error": ft.CURSOR_NOT_IN_FRONT}
    assert ft.cmd_combo("frmA", "cboA", text="x") == {"error": ft.CURSOR_NOT_IN_FRONT}


def test_cursor_duration_grows_slowly_with_the_distance():
    width = 1920  # half width 960 px takes the set seconds
    assert fs.w32.cursor_duration(960, 0.6, width) == pytest.approx(0.6)
    short, long_ = fs.w32.cursor_duration(192, 0.6, width), fs.w32.cursor_duration(1920, 0.6, width)
    assert 0.25 < short < 0.4 and 0.7 < long_ < 0.85  # 10x the way, not 10x the time
    assert fs.w32.cursor_duration(1920, 0.6, 1920) == pytest.approx(fs.w32.cursor_duration(3840, 0.6, 3840))
    assert fs.w32.cursor_duration(0, 0.6, width) == 0 and fs.w32.cursor_duration(500, 0, width) == 0