"""
Tests for attaching to a running Access instance and for the foreground rule, without Access.

Run with:
    python -m pytest tests/test_attach.py
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from msaccess_ui_pilot import actions as ft  # noqa: E402
from msaccess_ui_pilot import session as fs  # noqa: E402


class _Project:
    def __init__(self, full_name):
        self.FullName = full_name


class _App:
    def __init__(self, full_name):
        self.CurrentProject = _Project(full_name)
        self.quit_called = False

    def Quit(self, option):
        self.quit_called = True


@pytest.fixture
def instances(monkeypatch):
    """Running instances: pid -> database ('' = none open); pid 30 has a dialog open."""
    dbs = {10: r"X:\Apps\A.accdb", 20: r"X:\Apps\B.accdb", 30: r"X:\Apps\A.accdb", 40: ""}
    apps = {pid: _App(db) for pid, db in dbs.items()}
    monkeypatch.setattr(fs, "msaccess_pids", lambda: set(dbs))
    monkeypatch.setattr(fs.w32, "main_window", lambda pid: pid * 100)
    monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: hwnd != 3000)
    monkeypatch.setattr(fs.w32, "window_thread_pid", lambda hwnd: (hwnd + 1, hwnd // 100))
    monkeypatch.setattr(fs, "_app_from_window", lambda hwnd: apps[hwnd // 100])
    monkeypatch.setattr(fs, "normalized_path", lambda p: p.lower())
    # Restart Manager: who has the file open (pid 40 has nothing open)
    monkeypatch.setattr(fs.os.path, "isfile", lambda p: True)
    monkeypatch.setattr(fs.w32, "pids_using_file",
                        lambda p: {pid for pid, db in dbs.items() if db and db.lower() == p.lower()} | {999})
    return apps


def test_attach_by_path(instances):
    s = fs.FormTestSession(None).attach(path=r"x:\apps\b.accdb")
    assert (s.pid, s.main_hwnd, s.thread_id, s.attached) == (20, 2000, 2001, True)
    assert s.source_path == r"X:\Apps\B.accdb"


def test_attach_by_pid(instances):
    s = fs.FormTestSession(None).attach(pid=10)
    assert s.pid == 10 and s.source_path == r"X:\Apps\A.accdb"


def test_attach_skips_instance_with_dialog(instances):
    # pid 30 has A open too, but a modal dialog: not bound, so A is unique
    s = fs.FormTestSession(None).attach(path=r"X:\Apps\A.accdb")
    assert s.pid == 10


def test_attach_two_matches_needs_pid(instances, monkeypatch):
    monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: True)
    with pytest.raises(RuntimeError, match=r"2 Access instances .*PIDs 10, 30"):
        fs.FormTestSession(None).attach(path=r"X:\Apps\A.accdb")
    assert fs.FormTestSession(None).attach(pid=30, path=r"X:\Apps\A.accdb").pid == 30


def test_attach_pid_and_path_must_match(instances):
    with pytest.raises(RuntimeError, match="no running Access instance with PID 20 and database"):
        fs.FormTestSession(None).attach(pid=20, path=r"X:\Apps\A.accdb")


def test_attach_needs_an_open_database(instances):
    with pytest.raises(RuntimeError, match="PID 40: no database open"):
        fs.FormTestSession(None).attach(pid=40)


def test_attach_does_not_change_the_window_state(instances):
    with pytest.raises(ValueError, match="window state of an attached instance"):
        fs.FormTestSession("behind").attach(pid=10)


def test_attach_by_path_calls_only_instances_with_the_file(instances, monkeypatch):
    called = []
    original = fs._app_from_window
    monkeypatch.setattr(fs, "_app_from_window", lambda hwnd: called.append(hwnd // 100) or original(hwnd))
    fs.FormTestSession(None).attach(path=r"X:\Apps\B.accdb")
    assert called == [20]  # 999 (no Access) and the instances without B were never called


def test_pids_using_file_sees_own_open_file(tmp_path):
    import os

    path = tmp_path / "locked.txt"
    with open(path, "w") as handle:
        handle.write("x")
        handle.flush()
        assert os.getpid() in fs.w32.pids_using_file(str(path))


def test_attach_needs_pid_or_path(instances):
    with pytest.raises(ValueError):
        fs.FormTestSession(None).attach()


def test_stop_of_attached_instance_only_lets_go(instances, monkeypatch):
    killed = []
    monkeypatch.setattr(fs, "_kill_pid", killed.append)
    s = fs.FormTestSession(None).attach(pid=20)
    report = s.stop()
    assert report == {"pid": 20, "detached": True}
    assert not instances[20].quit_called and not killed
    assert not s.running


def test_allow_foreground_defaults():
    assert fs.FormTestSession("hidden").allow_foreground is False
    assert fs.FormTestSession("behind").allow_foreground is False
    assert fs.FormTestSession("front").allow_foreground is True
    assert fs.FormTestSession(None).allow_foreground is False
    assert fs.FormTestSession(None, allow_foreground=True).allow_foreground is True
    assert fs.FormTestSession("front", allow_foreground=False).allow_foreground is False


def test_unknown_window_state():
    with pytest.raises(ValueError):
        fs.FormTestSession("minimized")


# -- foreground rule in the results ---------------------------------------------------------------

class _FgSession:
    running = True
    pid = 1

    def __init__(self, allow, is_own):
        self.allow_foreground = allow
        self._is_own = is_own

    def foreground(self):
        return {"is_own": self._is_own}

    def modal_state(self):
        return {"open": False, "main_enabled": True, "dialogs": []}


@pytest.mark.parametrize("allow, is_own, ok, error", [
    (False, False, True, False),
    (False, True, False, True),
    (True, True, True, False),
    (True, False, True, False),
])
def test_foreground_rule(allow, is_own, ok, error):
    result = ft._result(_FgSession(allow, is_own))
    assert result["foreground_ok"] is ok
    assert ("error" in result) is error
    assert ("access_in_foreground" in result) is allow


# -- cmd_session arguments -------------------------------------------------------------------------

@pytest.fixture
def no_session(monkeypatch):
    monkeypatch.setattr(ft, "_session", None)


def test_start_needs_open_path_or_attach(no_session):
    with pytest.raises(ValueError, match="open_path .* or attach_pid/attach_path"):
        ft.cmd_session("start")


def test_start_rejects_open_path_with_attach(no_session):
    with pytest.raises(ValueError, match="not both"):
        ft.cmd_session("start", open_path="x.accdb", attach_pid=10)


def test_start_attach_reports_the_instance(no_session, instances, monkeypatch):
    monkeypatch.setattr(fs.w32, "foreground_info", lambda pid: {"is_own": False})
    monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: [])
    monkeypatch.setattr(fs.FormTestSession, "call_with_timeout",
                        lambda self, label, fn, timeout=5.0: {"status": "ok", "value": ["frmMain"]})
    result = ft.cmd_session("start", attach_path=r"X:\Apps\B.accdb")
    assert result["open_forms"] == ["frmMain"]
    assert result["attached"] is True and result["pid"] == 20
    assert result["database"] == r"X:\Apps\B.accdb"
    assert ft.cmd_session("stop") == {"stopped": True, "pid": 20, "detached": True}


def test_front_action(no_session, instances, monkeypatch):
    monkeypatch.setattr(fs.w32, "foreground_info", lambda pid: {"is_own": True})
    monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: [])
    monkeypatch.setattr(fs.FormTestSession, "call_with_timeout",
                        lambda self, label, fn, timeout=5.0: {"status": "ok", "value": []})
    activated = []
    monkeypatch.setattr(fs.w32, "activate_window", lambda hwnd: activated.append(hwnd) or True)
    ft.cmd_session("start", attach_pid=20)
    assert ft._session.allow_foreground is False and activated == []  # attach leaves the window alone
    result = ft.cmd_session("front")
    assert activated == [2000] and result["front"] is True and "error" not in result
    assert result["foreground_ok"] is True and ft._session.allow_foreground is True
    monkeypatch.setattr(fs.w32, "activate_window", lambda hwnd: False)
    assert "by hand" in ft.cmd_session("front")["error"]
    ft.cmd_session("stop")


def test_front_needs_a_session(no_session):
    with pytest.raises(RuntimeError, match="no form test session"):
        ft.cmd_session("front")
