"""
Access session for focus-free UI automation (``msaccess_ui_pilot_*`` tools).

- Own instance: ``DispatchEx`` always starts a new Access process (never the
  user's running Access), kept hidden; ``Application.Visible = True`` can
  activate Access.
- It opens the database itself (shared), without changing any setting.
- Shutdown terminates only the own PID.
- Attached instance (``attach``): a running Access the caller names by PID
  and/or database path; window state unchanged, stop only lets go.

Window state of an own instance: ``hidden`` (default), ``behind`` (shown
without activation) or ``front`` (shown and brought to the foreground, e.g.
for screen recordings).  Access may be the foreground window only with
``front`` or ``allow_foreground``.  Input is window messages in every state.
Never minimized: a minimized Access has no focus window, keys go nowhere.

Threading: create and use a session on one thread (the server's COM thread).
``call_with_timeout`` marshals the Access proxy to a worker thread for calls
that may raise a modal dialog; such a call blocks until the dialog is answered,
while read-only COM calls from other threads are still served.
"""

import logging
import os
import subprocess
import threading
import time
from pathlib import Path
from typing import Any, Callable, Optional

from . import menu as mnu
from . import win32 as w32

log = logging.getLogger("msaccess_ui_pilot")

AC_QUIT_SAVE_NONE = 2
WINDOW_STATES = ("hidden", "behind", "front")

_HRESULT_NAMES = {
    -2147418111: "RPC_E_CALL_REJECTED",
    -2147417846: "RPC_E_SERVERCALL_RETRYLATER",
    -2147023174: "RPC_S_SERVER_UNAVAILABLE",
    -2147417848: "RPC_E_DISCONNECTED",
    -2147352567: "DISP_E_EXCEPTION",
}


DIALOG_APPEARS = 0.3  # seconds: longest wait for the dialog after Access disabled its main window


class DialogOpen(RuntimeError):
    """A modal window of the own Access is open; a blocking COM call would hang."""

    def __init__(self, dialogs: list[dict]):
        self.dialogs = dialogs
        titles = ", ".join(repr(d.get("title", "")) for d in dialogs) or "(main window disabled)"
        super().__init__(f"modal dialog open in the test instance: {titles}")


class ForeignInstance(RuntimeError):
    """COM returned an Access process that was already running before the start."""


def msaccess_pids() -> set[int]:
    """PIDs of all running MSACCESS.EXE processes (empty set if tasklist fails)."""
    try:
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq MSACCESS.EXE", "/FO", "CSV", "/NH"],
            capture_output=True, text=True, errors="replace", timeout=10,
        ).stdout
    except (OSError, subprocess.SubprocessError):
        return set()
    pids = set()
    for line in (out or "").splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) > 1 and parts[0].lower().strip('"') == "msaccess.exe":
            try:
                pids.add(int(parts[1]))
            except ValueError:
                pass
    return pids


def wait_pid_gone(pid: int, timeout: float = 10.0) -> bool:
    """Wait until process pid has ended; True if it has.  Pumps waiting messages
    meanwhile, so the calling COM apartment stays responsive."""
    import pythoncom

    try:
        handle = w32.open_process_for_wait(pid)
    except OSError as exc:
        raise RuntimeError(f"cannot wait for Access PID {pid}: {exc}") from exc
    if not handle:
        return True
    try:
        end = time.monotonic() + timeout
        while True:
            if w32.wait_handle(handle, 50):
                return True
            if time.monotonic() >= end:
                return False
            pythoncom.PumpWaitingMessages()
    finally:
        w32.close_handle(handle)


def _kill_pid(pid: int) -> None:
    """Terminate exactly this process -- never by image name, never a tree."""
    subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True, timeout=15)


class AsyncCall:
    """One COM call on a worker thread with its own apartment and a marshalled
    Access proxy.  wait() returns after the timeout even if the call still blocks."""

    def __init__(self, app: Any, label: str, fn: Callable[[Any], Any]):
        import pythoncom

        self.label = label
        self.result: dict = {"call": label, "status": "pending"}
        self._fn = fn
        self._stream = pythoncom.CoMarshalInterThreadInterfaceInStream(pythoncom.IID_IDispatch, app._oleobj_)
        self._t0 = time.monotonic()
        self._thread = threading.Thread(target=self._run, name=f"form-call-{label}", daemon=True)
        self._thread.start()

    def _run(self) -> None:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            disp = pythoncom.CoGetInterfaceAndReleaseStream(self._stream, pythoncom.IID_IDispatch)
            value = self._fn(win32com.client.Dispatch(disp))
            if not isinstance(value, (int, float, str, bool, type(None), tuple, list, dict)):
                value = str(value)  # COM objects must not leave the worker apartment
            self.result.update(status="ok", value=value)
        except pythoncom.com_error as exc:
            self.result.update(status="com_error", hresult=exc.hresult,
                               hresult_name=_HRESULT_NAMES.get(exc.hresult, ""), error=str(exc)[:300])
        except Exception as exc:  # noqa: BLE001 - reported to the caller
            self.result.update(status="error", error=repr(exc)[:300])
        finally:
            self.result["ms"] = round((time.monotonic() - self._t0) * 1000)
            pythoncom.CoUninitialize()

    @property
    def done(self) -> bool:
        return not self._thread.is_alive()

    def wait(self, timeout: float) -> dict:
        self._thread.join(timeout)
        snapshot = dict(self.result)
        if not self.done:
            snapshot.update(status="timeout", ms=round((time.monotonic() - self._t0) * 1000))
        return snapshot


# Pace of visible operation (screen recordings): a base setting (the ratio of
# typing, cursor and pauses) and a speed factor on it.  The defaults are the
# speed of automated tests: 100 characters per second, no pause.
BASE_DEFAULTS = {"typing_cps": 100.0, "cursor_seconds": 0.6, "action_pause": 0.0}
# (lowest, highest) allowed value; typing_cps and speed must be > 0
BASE_LIMITS = {"typing_cps": (0.0, 1000.0), "cursor_seconds": (0.0, 10.0), "action_pause": (0.0, 10.0)}
SPEED_LIMITS = (0.05, 20.0)


def _number(name: str, value: Any, low: float, high: float, positive: bool = False) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"{name} must be a number, got {value!r}")
    if not low <= value <= high or (positive and value <= 0):
        raise ValueError(f"{name} must be {'above' if positive else 'at least'} {low:g} and at most {high:g}, "
                         f"got {value}")
    return float(value)


def effective_pace(base: dict, speed: float) -> dict:
    """The values in use: base setting scaled by speed (2 = twice as fast)."""
    return {"typing_delay": 1.0 / (base["typing_cps"] * speed),
            "cursor_seconds": base["cursor_seconds"] / speed,
            "action_pause": base["action_pause"] / speed}


def normalized_path(path: str) -> str:
    """Absolute long path in lower case, for comparing database paths
    (8.3 short names and case differ between callers and Access)."""
    import ctypes

    full = os.path.abspath(path)
    buf = ctypes.create_unicode_buffer(1024)
    length = ctypes.windll.kernel32.GetLongPathNameW(full, buf, 1024)
    if 0 < length < 1024:
        full = buf.value
    return os.path.normcase(full)


def _app_from_window(hwnd: int) -> Any:
    """Application object of the Access instance behind main window hwnd, or None."""
    import pythoncom
    import win32com.client

    ptr = w32.native_om_pointer(hwnd)
    if not ptr:
        return None
    try:
        # ObjectFromAddress adds its own reference; the one from
        # AccessibleObjectFromWindow is released below, else the instance
        # could not end while this process runs.
        obj = pythoncom.ObjectFromAddress(ptr, pythoncom.IID_IDispatch)
    finally:
        w32.release_pointer(ptr)
    return win32com.client.Dispatch(obj)


def find_instances(pid: Optional[int] = None, path: Optional[str] = None) -> dict:
    """Running Access instances that match pid and/or path.

    Returns {"matches": [{"pid", "hwnd", "app", "database"}], "skipped": [...]}.
    By path, the candidates are the Access processes that have the file open
    (Restart Manager, no COM), so other instances -- the user's included --
    are never called.  An instance with a modal dialog open is skipped (a COM
    call could block); an instance without an open database never matches."""
    wanted = normalized_path(path) if path else None
    if pid:
        pids = [pid]
    elif path:
        if not os.path.isfile(path):
            raise FileNotFoundError(f"database not found: {path}")
        pids = sorted(w32.pids_using_file(os.path.abspath(path)) & msaccess_pids())
    else:
        raise ValueError("find_instances needs pid and/or path")
    matches, skipped = [], []
    for candidate in pids:
        hwnd = w32.main_window(candidate)
        if not hwnd:
            skipped.append({"pid": candidate, "reason": "no Access main window"})
            continue
        if not w32.is_enabled(hwnd):
            skipped.append({"pid": candidate, "reason": "a modal dialog is open"})
            continue
        app = _app_from_window(hwnd)
        if app is None:
            skipped.append({"pid": candidate, "reason": "no object model behind the main window"})
            continue
        try:
            database = app.CurrentProject.FullName or ""
        except Exception:  # noqa: BLE001 - no database open
            database = ""
        if not database:
            skipped.append({"pid": candidate, "reason": "no database open"})
            continue
        if wanted and normalized_path(database) != wanted:
            continue
        matches.append({"pid": candidate, "hwnd": hwnd, "app": app, "database": database})
    return {"matches": matches, "skipped": skipped}


class FormTestSession:
    """Access instance for UI automation: an own instance that opens a database
    (start), or a running instance the caller names (attach)."""

    def __init__(self, window_state: Optional[str] = "hidden", allow_foreground: Optional[bool] = None):
        if window_state is not None and window_state not in WINDOW_STATES:
            raise ValueError(f"window_state must be one of {WINDOW_STATES}, got {window_state!r}")
        self.window_state = window_state
        # Access may be the foreground window only when the caller says so:
        # always for 'front', on request for an attached instance.
        self.allow_foreground = bool(allow_foreground) if allow_foreground is not None \
            else window_state == "front"
        self.attached = False
        self.base = dict(BASE_DEFAULTS)
        self.speed = 1.0
        self.show_cursor = False
        self.app: Any = None
        self.pid = 0
        self.main_hwnd = 0
        self.thread_id = 0
        self.source_path: Optional[str] = None
        self.warnings: list[str] = []
        self.click_suppressed = False  # by a double click while Access is hidden, see actions.CLICK_SUPPRESSED

    # -- settings ----------------------------------------------------------------------------

    def configure(self, typing_cps: Optional[float] = None, cursor_seconds: Optional[float] = None,
                  action_pause: Optional[float] = None, speed: Optional[float] = None,
                  show_cursor: Optional[bool] = None) -> dict:
        """Change the base setting, the speed factor and the cursor display;
        only the values given change.  Nothing changes if one value is invalid."""
        base = dict(self.base)
        for name, value in (("typing_cps", typing_cps), ("cursor_seconds", cursor_seconds),
                            ("action_pause", action_pause)):
            if value is not None:
                low, high = BASE_LIMITS[name]
                base[name] = _number(name, value, low, high, positive=name == "typing_cps")
        new_speed = self.speed if speed is None else _number("speed", speed, *SPEED_LIMITS)
        if show_cursor and not self.allow_foreground:
            raise ValueError("show_cursor needs Access in the foreground: window_state 'front', the session "
                             "action 'front' or allow_foreground=true (the real mouse cursor moves over the screen)")
        self.base, self.speed = base, new_speed
        if show_cursor is not None:
            self.show_cursor = bool(show_cursor)
        return self.settings()

    def effective(self) -> dict:
        return effective_pace(self.base, self.speed)

    def settings(self) -> dict:
        effective = {name: round(value, 4) for name, value in self.effective().items()}
        return {"base": dict(self.base), "speed": self.speed, "effective": effective,
                "show_cursor": self.show_cursor}

    def bring_to_front(self) -> bool:
        """Bring the Access window to the foreground (own or attached instance)
        and allow the foreground from now on.  True if Access is in front."""
        self.allow_foreground = True
        return w32.activate_window(self.main_hwnd)

    # -- lifecycle ---------------------------------------------------------------------------

    @property
    def running(self) -> bool:
        return self.app is not None

    def attach(self, pid: Optional[int] = None, path: Optional[str] = None) -> "FormTestSession":
        """Use the running instance with this PID and/or this database open.

        The window state is not changed, and stop() only
        lets go of the instance: it belongs to whoever opened it."""
        if self.running:
            raise RuntimeError("form test session already running")
        if not pid and not path:
            raise ValueError("attach needs pid and/or path")
        if self.window_state is not None:
            raise ValueError("the window state of an attached instance is not changed: omit window_state")
        found = find_instances(pid, path)
        matches = found["matches"]
        if not matches:
            what = " and ".join(filter(None, [f"PID {pid}" if pid else "", f"database {path}" if path else ""]))
            details = "; ".join(f"PID {s['pid']}: {s['reason']}" for s in found["skipped"])
            raise RuntimeError(f"no running Access instance with {what}" + (f" ({details})" if details else ""))
        if len(matches) > 1:
            raise RuntimeError(f"{len(matches)} Access instances have {path} open "
                               f"(PIDs {', '.join(str(m['pid']) for m in matches)}): pass pid as well")
        match = matches[0]
        self.app, self.pid, self.main_hwnd = match["app"], match["pid"], match["hwnd"]
        self.thread_id = w32.window_thread_pid(self.main_hwnd)[0]
        self.source_path = match["database"]
        self.attached = True
        log.info("Form test session: attached to PID %s (%s)", self.pid, Path(self.source_path).name)
        return self

    def start(self, open_path: str) -> "FormTestSession":
        """Start an own Access instance and open the database (shared)."""
        if self.running:
            raise RuntimeError("form test session already running")
        if self.window_state is None:
            self.window_state = "hidden"
        source = Path(open_path).resolve()
        if not source.is_file():
            raise FileNotFoundError(f"database not found: {source}")
        self.source_path = str(source)
        self.warnings = []
        others = sorted(w32.pids_using_file(str(source)) & msaccess_pids())
        if others:
            self.warnings.append(f"{source.name} is already open in Access (PID {', '.join(map(str, others))}); "
                                 "this session starts another instance. To use the running one, pass attach_path.")

        try:
            self._launch()
            if self.window_state == "behind":
                w32.show_no_activate(self.main_hwnd)
            self.app.OpenCurrentDatabase(self.source_path, False)
            if self.window_state == "front":
                self.bring_to_front()
        except BaseException:
            self.stop()
            raise
        log.info("Form test session: PID %s, %s, %s", self.pid, self.window_state, source.name)
        return self

    def _launch(self) -> None:
        import win32com.client

        before = msaccess_pids()
        # DispatchEx always starts a new local server process; GetActiveObject
        # or Dispatch could hand back the user's running Access.
        app = win32com.client.DispatchEx("Access.Application")
        try:
            hwnd = app.hWndAccessApp
            hwnd = int(hwnd() if callable(hwnd) else hwnd)
            thread_id, pid = w32.window_thread_pid(hwnd)
        except Exception:
            for pid in msaccess_pids() - before:
                _kill_pid(pid)
            raise
        if not pid or pid in before:
            # Not ours: drop the reference, never quit or kill it.
            raise ForeignInstance(f"COM returned an Access process that was already running (PID {pid})")
        self.app, self.main_hwnd, self.thread_id, self.pid = app, hwnd, thread_id, pid

    def stop(self) -> dict:
        """Own instance: quit without saving and make sure the own PID is gone.
        Attached instance: only let go of it."""
        if self.attached:
            report = {"pid": self.pid, "detached": True}
            if self.open_menu() is not None:
                report["warning"] = "a context menu of the instance is still open"
            self.app = None
            self.attached = False
            self.pid = self.main_hwnd = self.thread_id = 0
            self.source_path = None
            return report
        report = {"pid": self.pid, "quit": None, "killed": False}
        wait_for_exit = True
        if self.app is not None and self.pid and not mnu.close_menu(self.pid):
            report["quit"] = "skipped: context menu open"
            self.app = None
            wait_for_exit = False
        if self.app is not None and self.pid and self.modal_state()["open"]:
            # Quit would block behind the modal dialog: terminate the own PID.
            report["quit"] = "skipped: modal dialog open"
            self.app = None
            wait_for_exit = False
        if self.app is not None:
            try:
                self.app.Quit(AC_QUIT_SAVE_NONE)
                report["quit"] = "ok"
            except Exception as exc:  # noqa: BLE001 - fall back to terminating the own PID
                report["quit"] = f"error: {exc}"[:200]
            self.app = None
        if self.pid:
            gone = False
            if wait_for_exit:
                try:
                    gone = wait_pid_gone(self.pid, timeout=10.0)
                except RuntimeError as exc:
                    log.warning("Form test session: %s", exc)
            if not gone:
                log.warning("Form test session: Access PID %s still running, terminating it", self.pid)
                _kill_pid(self.pid)
                report["killed"] = True
        self.pid = self.main_hwnd = self.thread_id = 0
        self.source_path = None
        return report

    # -- state without COM -------------------------------------------------------------------

    def foreground(self) -> dict:
        return w32.foreground_info(self.pid)

    def modal_state(self) -> dict:
        """Is a modal window open?  Uses only window queries, safe while a dialog blocks Access.

        Access disables its main window up to about 16 ms before the dialog is
        visible (measured with an acDialog form): wait for it, so that an open
        dialog is not reported without its description."""
        end = time.monotonic() + DIALOG_APPEARS
        windows = w32.modal_windows(self.pid)
        while not windows and not w32.is_enabled(self.main_hwnd) and time.monotonic() < end:
            time.sleep(0.01)
            windows = w32.modal_windows(self.pid)
        dialogs = [w32.dialog_info(w["hwnd"]) if w["class"] == "#32770"
                   else {"hwnd": w["hwnd"], "class": w["class"], "title": w["title"]}
                   for w in windows]
        main_enabled = w32.is_enabled(self.main_hwnd)
        return {"open": bool(dialogs) or not main_enabled, "main_enabled": main_enabled, "dialogs": dialogs}

    def open_menu(self) -> Optional[mnu.OpenMenu]:
        """The open context menu of the instance, or None.  No call into the object model."""
        return mnu.find_menu(self.pid)

    def wait_for_modal(self, timeout: float, known: frozenset = frozenset()) -> Optional[dict]:
        """First modal window of the own PID that is not in `known` (hwnds), or None."""
        end = time.monotonic() + timeout
        while True:
            for window in w32.modal_windows(self.pid):
                if window["hwnd"] not in known:
                    return window
            if time.monotonic() >= end:
                return None
            time.sleep(0.05)

    def focus_window(self) -> int:
        hwnd = w32.focus_window(self.thread_id)
        if not hwnd:
            raise RuntimeError("Access has no focus window (it lost the foreground, is minimized, or nothing "
                               "is focused): no key was sent. Click the control first, then send the keys.")
        return hwnd

    def restore_active(self) -> bool:
        """Call before a click.  When the user switches from Access to another
        program, Windows sends WM_ACTIVATEAPP 0; from then on Access sets no focus
        window, not even after a click, and keys go nowhere.  Tell this instance that
        it is active again; the click then sets the focus.  True if it was needed."""
        if w32.focus_window(self.thread_id) or w32.is_iconic(self.main_hwnd) or self.foreground()["is_own"]:
            return False
        w32.post_app_active(self.main_hwnd)
        return True

    # -- COM -----------------------------------------------------------------------------------

    def ensure_no_modal(self) -> None:
        state = self.modal_state()
        if state["open"]:
            raise DialogOpen(state["dialogs"])

    def sync(self) -> None:
        """COM round trip.  Access serves it from its message loop after the
        messages posted before it, so posted input has been processed."""
        self.ensure_no_modal()
        self.app.Eval("1")

    def start_call(self, label: str, fn: Callable[[Any], Any]) -> AsyncCall:
        """Start fn(app) on a worker thread and return the handle (for a late result)."""
        if not self.running:
            raise RuntimeError("form test session not running")
        return AsyncCall(self.app, label, fn)

    def call_with_timeout(self, label: str, fn: Callable[[Any], Any], timeout: float = 5.0) -> dict:
        """Run fn(app) on a worker thread.  Use it for calls that can raise a
        modal dialog (saving a record, methods that fire events).  On timeout
        the result says so and the call keeps running until the dialog is
        answered; check modal_state() and answer it."""
        return self.start_call(label, fn).wait(timeout)
