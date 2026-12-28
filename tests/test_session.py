"""
Tests for msaccess_ui_pilot.session without Access.

win32com and pythoncom are imported inside the functions under test, so stubs
in sys.modules are enough (same approach as test_attach_policy.py).  Process
helpers from core are patched: nothing is started or killed.

Run with:
    python -m pytest tests/test_session.py
"""

import os
import sys
import threading
import types
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from msaccess_ui_pilot import session as fs  # noqa: E402

OWN_PID, USER_PID = 5000, 4000


class _FakeApp:
    def __init__(self, hwnd=0x1234):
        object.__setattr__(self, "calls", [])
        object.__setattr__(self, "_hwnd", hwnd)

    def __setattr__(self, name, value):
        self.calls.append(("set", name, value))
        object.__setattr__(self, name, value)

    def hWndAccessApp(self):
        return self._hwnd

    def OpenCurrentDatabase(self, path, exclusive=False):
        self.calls.append(("open", path, exclusive))

    def Quit(self, option):
        self.calls.append(("quit", option))

    def Eval(self, expr):
        self.calls.append(("eval", expr))
        return 1


class _FakeWin32Com:
    def __init__(self, app):
        self.app = app

    def DispatchEx(self, prog_id):
        assert prog_id == "Access.Application"
        return self.app

    def GetActiveObject(self, prog_id):  # pragma: no cover - must never run
        raise AssertionError("the form session must never attach to a running Access")

    def Dispatch(self, obj):
        return obj


@pytest.fixture
def env(monkeypatch, tmp_path):
    """Stubbed COM and process helpers; returns a namespace to steer them."""
    state = types.SimpleNamespace(app=_FakeApp(), pid=OWN_PID, before={USER_PID}, gone=True,
                                  killed=[], shown=[])
    fake = _FakeWin32Com(state.app)
    win32com = types.ModuleType("win32com")
    win32com.client = fake
    monkeypatch.setitem(sys.modules, "win32com", win32com)
    monkeypatch.setitem(sys.modules, "win32com.client", fake)

    monkeypatch.setattr(fs, "msaccess_pids", lambda: set(state.before))
    monkeypatch.setattr(fs, "wait_pid_gone", lambda pid, timeout=10.0: state.gone)
    monkeypatch.setattr(fs, "_kill_pid", lambda pid: state.killed.append(pid))
    monkeypatch.setattr(fs.w32, "window_thread_pid", lambda hwnd: (77, state.pid))
    monkeypatch.setattr(fs.w32, "show_no_activate", lambda hwnd: state.shown.append(hwnd))
    monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: [])
    monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: True)
    monkeypatch.setattr(fs.w32, "pids_using_file", lambda path: state.using)
    state.using = set()

    db = tmp_path / "Orders.accdb"
    db.write_bytes(b"front end")
    state.db = db
    return state


def test_start_opens_the_file_shared_without_settings(env):
    session = fs.FormTestSession().start(str(env.db))
    try:
        opened = [c[1:] for c in env.app.calls if c[0] == "open"]
        assert opened == [(str(env.db.resolve()), False)]
        assert not [c for c in env.app.calls if c[0] == "set"]  # no setting changed
        assert session.pid == OWN_PID and session.thread_id == 77 and session.warnings == []
    finally:
        session.stop()


def test_start_warns_if_another_access_has_the_file_open(env):
    env.using = {USER_PID, 999}  # 999 is no Access process
    session = fs.FormTestSession().start(str(env.db))
    try:
        assert len(session.warnings) == 1
        assert f"PID {USER_PID})" in session.warnings[0] and "attach_path" in session.warnings[0]
        assert [c[0] for c in env.app.calls].count("open") == 1  # opened anyway
    finally:
        session.stop()


def test_hidden_is_never_shown_and_visible_never_set(env):
    session = fs.FormTestSession("hidden").start(str(env.db))
    session.stop()
    assert env.shown == []
    assert not [c for c in env.app.calls if c[:2] == ("set", "Visible")]


def test_behind_is_shown_without_activation(env):
    session = fs.FormTestSession("behind").start(str(env.db))
    session.stop()
    assert env.shown == [0x1234]


def test_invalid_window_state():
    with pytest.raises(ValueError):
        fs.FormTestSession("minimized")


def test_missing_database(env, tmp_path):
    with pytest.raises(FileNotFoundError):
        fs.FormTestSession().start(str(tmp_path / "missing.accdb"))


def test_foreign_instance_is_left_alone(env):
    """COM handed back a process that ran before: no Quit, no kill."""
    env.pid = USER_PID
    session = fs.FormTestSession()
    with pytest.raises(fs.ForeignInstance):
        session.start(str(env.db))
    assert ("quit", fs.AC_QUIT_SAVE_NONE) not in env.app.calls
    assert env.killed == []


def test_failed_window_lookup_kills_only_new_processes(env, monkeypatch):
    env.before = {USER_PID}

    def broken(hwnd):
        env.before = {USER_PID, OWN_PID}  # the new process appeared meanwhile
        raise OSError("no window")

    monkeypatch.setattr(fs.w32, "window_thread_pid", broken)
    with pytest.raises(OSError):
        fs.FormTestSession().start(str(env.db))
    assert env.killed == [OWN_PID]


def test_stop_quits(env):
    session = fs.FormTestSession().start(str(env.db))
    report = session.stop()
    assert ("quit", fs.AC_QUIT_SAVE_NONE) in env.app.calls
    assert report == {"pid": OWN_PID, "quit": "ok", "killed": False}
    assert not session.running and env.db.exists()


def test_stop_with_open_dialog_skips_quit_and_kills_own_pid(env, monkeypatch):
    """Quit would block behind a modal dialog."""
    session = fs.FormTestSession().start(str(env.db))
    monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: [{"hwnd": 9, "class": "#32770", "title": "x"}])
    monkeypatch.setattr(fs.w32, "dialog_info", lambda hwnd: {"hwnd": hwnd, "title": "x"})
    report = session.stop()
    assert ("quit", fs.AC_QUIT_SAVE_NONE) not in env.app.calls
    assert report["quit"].startswith("skipped")
    assert env.killed == [OWN_PID]


def test_containers_survive_the_worker_thread(fake_pythoncom):
    result = fs.AsyncCall(_app_proxy(), "point", lambda app: (1, 2, 3)).wait(2)
    assert result["value"] == (1, 2, 3)


def test_stop_kills_own_pid_if_it_stays(env):
    env.gone = False
    session = fs.FormTestSession().start(str(env.db))
    report = session.stop()
    assert env.killed == [OWN_PID]
    assert report["killed"] is True


def test_sync_refuses_while_a_dialog_is_open(env, monkeypatch):
    session = fs.FormTestSession().start(str(env.db))
    try:
        monkeypatch.setattr(fs.w32, "modal_windows",
                            lambda pid: [{"hwnd": 9, "class": "OFormPopup", "title": "frmPick"}])
        monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: False)
        with pytest.raises(fs.DialogOpen, match="frmPick"):
            session.sync()
        assert ("eval", "1") not in env.app.calls
    finally:
        session.stop()


def test_sync_without_dialog(env, monkeypatch):
    session = fs.FormTestSession().start(str(env.db))
    try:
        monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: [])
        monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: True)
        session.sync()
        assert ("eval", "1") in env.app.calls
    finally:
        session.stop()


def test_disabled_main_window_counts_as_modal(env, monkeypatch):
    session = fs.FormTestSession().start(str(env.db))
    try:
        monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: [])
        monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: False)
        assert session.modal_state() == {"open": True, "main_enabled": False, "dialogs": []}
    finally:
        session.stop()


def test_modal_state_waits_for_the_dialog(env, monkeypatch):
    """Access disables the main window shortly before the dialog is visible."""
    session = fs.FormTestSession().start(str(env.db))
    popup = {"hwnd": 7, "class": "OFormPopup", "title": "frmPopup"}
    answers = [[], [], [popup]]
    try:
        monkeypatch.setattr(fs.w32, "modal_windows", lambda pid: answers.pop(0) if len(answers) > 1 else answers[0])
        monkeypatch.setattr(fs.w32, "is_enabled", lambda hwnd: False)
        assert session.modal_state() == {"open": True, "main_enabled": False, "dialogs": [popup]}
    finally:
        answers[:] = [[]]
        session.stop()


# -- calls with timeout ----------------------------------------------------------------------

class _ComError(Exception):
    def __init__(self, hresult):
        super().__init__(f"hresult {hresult}")
        self.hresult = hresult


@pytest.fixture
def fake_pythoncom(monkeypatch):
    mod = types.ModuleType("pythoncom")
    mod.IID_IDispatch = "IID_IDispatch"
    mod.com_error = _ComError
    mod.CoMarshalInterThreadInterfaceInStream = lambda iid, obj: ("stream", obj)
    mod.CoGetInterfaceAndReleaseStream = lambda stream, iid: stream[1]
    mod.CoInitialize = lambda: None
    mod.CoUninitialize = lambda: None
    monkeypatch.setitem(sys.modules, "pythoncom", mod)
    client = types.SimpleNamespace(Dispatch=lambda obj: obj)
    monkeypatch.setitem(sys.modules, "win32com", types.SimpleNamespace(client=client))
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    return mod


def _app_proxy():
    return types.SimpleNamespace(_oleobj_="proxy")


def test_call_returns_value(fake_pythoncom):
    result = fs.AsyncCall(_app_proxy(), "eval", lambda app: 42).wait(2)
    assert result["status"] == "ok" and result["value"] == 42


def test_blocking_call_times_out_and_finishes_later(fake_pythoncom):
    release = threading.Event()
    call = fs.AsyncCall(_app_proxy(), "save", lambda app: release.wait(5) and "saved")
    assert call.wait(0.1)["status"] == "timeout"
    release.set()
    late = call.wait(2)
    assert late["status"] == "ok" and late["value"] == "saved"


def test_com_error_is_named(fake_pythoncom):
    def reject(app):
        raise _ComError(-2147418111)

    result = fs.AsyncCall(_app_proxy(), "probe", reject).wait(2)
    assert result["status"] == "com_error"
    assert result["hresult_name"] == "RPC_E_CALL_REJECTED"


def test_non_scalar_result_is_stringified(fake_pythoncom):
    result = fs.AsyncCall(_app_proxy(), "obj", lambda app: object()).wait(2)
    assert result["status"] == "ok" and isinstance(result["value"], str)


@pytest.mark.parametrize("focus, iconic, is_own, needed", [
    (0, False, False, True),  # lost the foreground
    (9, False, False, False),
    (0, True, False, False),
    (0, False, True, False),
])
def test_restore_active(monkeypatch, focus, iconic, is_own, needed):
    session = fs.FormTestSession()
    session.pid, session.main_hwnd, session.thread_id = OWN_PID, 0x1234, 77
    sent = []
    monkeypatch.setattr(fs.w32, "focus_window", lambda thread_id: focus)
    monkeypatch.setattr(fs.w32, "is_iconic", lambda hwnd: iconic)
    monkeypatch.setattr(fs.w32, "foreground_info", lambda pid: {"is_own": is_own})
    monkeypatch.setattr(fs.w32, "post", lambda *message: sent.append(message))
    assert session.restore_active() is needed
    assert sent == ([(0x1234, fs.w32.WM_ACTIVATEAPP, 1, 0)] if needed else [])


@pytest.mark.parametrize("output, expected", [
    (b"INFORMATION: Es werden keine Aufgaben ausgef\x81hrt.\r\n", set()),  # OEM code page, no Access running
    (b'"MSACCESS.EXE","4711","Console","1","90.000 K"\r\n', {4711}),
])
def test_msaccess_pids_reads_localized_output(monkeypatch, output, expected):
    run = fs.subprocess.run
    code = f"import sys; sys.stdout.buffer.write({output!r})"
    monkeypatch.setattr(fs.subprocess, "run", lambda args, **kwargs: run([sys.executable, "-c", code], **kwargs))
    assert fs.msaccess_pids() == expected
