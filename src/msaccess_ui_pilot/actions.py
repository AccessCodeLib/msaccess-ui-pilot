"""
Focus-free UI automation: implementations of the ``msaccess_ui_pilot_*`` commands.

The caller drives a form like a user -- clicks and keys as window messages to
the Access windows, never global input, never the foreground -- in an own,
hidden Access instance that opens the database (``session``).  State is
read through the object model.

The same functions serve the MCP server and the command line (``COMMANDS``).
They keep module state (one session) and must all run on one thread.

Rules (from experiments, see geometry / win32 docstrings):

- Preconditions (``msaccess_ui_pilot_prepare``) may bypass events: Bookmark, SetFocus,
  Value.  The tested action (click, keys, combo) uses only window messages.
- Every COM call that can fire events (open, close, SetFocus, Bookmark) runs on
  a worker thread with a timeout: an event procedure may show a MsgBox, which
  blocks that call until the dialog is answered.
- After input, a COM round trip (Eval "1") makes sure Access has processed the
  posted messages -- unless a modal dialog is open; then the result reports it.
"""

import datetime
import time
from typing import Any, Callable, Optional

from . import geometry as geo
from . import menu as mnu
from . import win32 as w32
from .hittest import FormHitTest
from .session import FormTestSession, log

AC_FORM = 2
AC_SAVE_NO = 2
AC_DATA_FORM = 2
AC_ACTIVE_DATA_OBJECT = -1
AC_NEW_REC = 5
AC_FORM_PROPERTY_SETTINGS = -1
AC_WINDOW_NORMAL = 0
VIEWS = {"form": 0, "datasheet": 3}  # acNormal, acFormDS
CURRENT_VIEW_DESIGN = 0
CURRENT_VIEW_DATASHEET = 2
DEFAULT_VIEW_CONTINUOUS = 1

# Control.ControlType
AC_LABEL, AC_COMMAND_BUTTON, AC_CHECK_BOX = 100, 104, 106
AC_TEXT_BOX, AC_LIST_BOX, AC_COMBO_BOX, AC_SUBFORM = 109, 110, 111, 112
TEXT_CONTROLS = (AC_TEXT_BOX, AC_COMBO_BOX)

DEFAULT_PROPERTIES = ("Value", "Enabled", "Locked", "Visible")
CALL_TIMEOUT = 5.0
SETTLE = 0.15  # seconds to let Access pick up posted messages before looking for a dialog

MENU_WAIT = 1.5  # seconds for a context menu to appear after a right click

DELETE_WARNING = ("Delete was sent. In an automation instance Access deletes records WITHOUT asking "
                  "for confirmation (no 'Delete record?' prompt).")

_session: Optional[FormTestSession] = None


# -- session handling ------------------------------------------------------------------------

def _require() -> FormTestSession:
    if _session is None or not _session.running:
        raise RuntimeError("no form test session: call msaccess_ui_pilot_session with action='start' first")
    return _session


def shutdown_session() -> None:
    """Stop the test session on server shutdown (else an Access process stays behind)."""
    global _session
    if _session is not None and _session.running:
        try:
            _session.stop()
        except Exception as exc:  # noqa: BLE001 - shutdown must go on
            log.warning("Form test session: stop on shutdown failed: %s", exc)
    _session = None


# -- helpers ------------------------------------------------------------------------------------

def _jsonable(value: Any) -> Any:
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.isoformat()
    return str(value)


# Calls that were still blocked (by a dialog) when their tool returned; they go
# on after the dialog is answered and msaccess_ui_pilot_dialog reports their result.
_pending: list = []


def _call(session: FormTestSession, label: str, fn: Callable[[Any], Any],
          timeout: float = CALL_TIMEOUT) -> Any:
    """COM call that may fire events, on a worker thread.  Raises if it failed
    or is still blocked (then most likely by a dialog, reported by _result)."""
    start_call = getattr(session, "start_call", None)
    if start_call is None:  # test doubles without worker threads
        result = session.call_with_timeout(label, fn, timeout)
    else:
        call = start_call(label, fn)
        result = call.wait(timeout)
        if result["status"] == "timeout":
            _pending.append(call)
    if result["status"] == "ok":
        return result.get("value")
    if result["status"] == "timeout":
        raise _Blocked(label)
    raise RuntimeError(f"{label}: {result.get('error', result['status'])}")


class _Blocked(RuntimeError):
    def __init__(self, label: str):
        super().__init__(f"{label} did not return within the timeout (a dialog may be open)")
        self.label = label


def _blocking(modal: dict) -> bool:
    """A message box blocks Access.  An acDialog form (OFormPopup) also
    disables the main window but is a form: it takes input and COM calls."""
    if not modal["open"]:
        return False
    boxes = [d for d in modal["dialogs"] if d.get("class") != "OFormPopup"]
    popups = [d for d in modal["dialogs"] if d.get("class") == "OFormPopup"]
    return bool(boxes) or not popups


def _open_menu(session: FormTestSession) -> Optional[mnu.OpenMenu]:
    find = getattr(session, "open_menu", None)
    return find() if find else None  # test doubles without menus


def _is_blocked(session: FormTestSession) -> bool:
    """A message box or a context menu is open: no further input or COM calls."""
    return _blocking(session.modal_state()) or _open_menu(session) is not None


def _settle_and_sync(session: FormTestSession) -> bool:
    """Wait for posted input to be processed.  False if a message box or a menu is open."""
    time.sleep(SETTLE)
    if _is_blocked(session):
        return False
    try:
        _call(session, "sync", lambda app: app.Eval("1"), timeout=3.0)
    except _Blocked:
        return False
    return not _is_blocked(session)


CLICK_SUPPRESSED = ("if {control} is a text box, its Click event did not run: after a double click a hidden Access "
                    "fires no Click for text boxes until a button, check box or label is clicked. Use window_state "
                    "'behind' to test double clicks")


def _left_click(session: FormTestSession, target: int, x: int, y: int, double: bool = False) -> bool:
    """Left click that fires Click once.  Whether Access needs the button-up is only
    known after it has processed the button-down (see win32.needs_left_up).

    False if Access suppresses the Click event (CLICK_SUPPRESSED).  A button-down
    outside the controls would end that, but fires the mouse events of the form."""
    complete = True
    for second in (False, True) if double else (False,):
        w32.post_left_down(target, x, y, double=second)
        if second and not w32.is_visible(target):
            session.click_suppressed = True
        if not _settle_and_sync(session) or not w32.is_window(target):
            break  # the click opened a dialog or closed the window: it is complete
        if w32.needs_left_up(target):
            complete = complete and (second or not session.click_suppressed)
            w32.post_left_up(target, x, y)
            if double and not second and not _settle_and_sync(session):
                break
        elif not second:
            session.click_suppressed = False
    return complete


def _resolve(app: Any, form: str, control: Optional[str] = None):
    """(form object that holds the control, control object) for 'ctl' or 'sfrSub.ctl'."""
    frm = app.Forms(form)
    if control is None:
        return frm, None
    parts = control.split(".")
    for name in parts[:-1]:
        frm = frm.Controls(name).Form
    return frm, frm.Controls(parts[-1])


def _form_state(app: Any, form: str) -> dict:
    return _frm_state(app.Forms(form), form)


def _record_prop(frm: Any, name: str) -> Any:
    """Dirty, NewRecord or CurrentRecord; None where Access refuses it (an
    unbound form without RecordSource raises 2427 for CurrentRecord)."""
    try:
        value = getattr(frm, name)
    except Exception:  # noqa: BLE001
        return None
    return value if name == "CurrentRecord" else bool(value)


def _frm_state(frm: Any, label: str) -> dict:
    state = {"form": label, "dirty": _record_prop(frm, "Dirty"), "new_record": _record_prop(frm, "NewRecord"),
             "current_record": _record_prop(frm, "CurrentRecord")}
    try:
        state["active_control"] = frm.ActiveControl.Name
    except Exception:
        state["active_control"] = None
    return state


def _open_forms(app: Any) -> list[str]:
    return [app.Forms(i).Name for i in range(app.Forms.Count)]


def _result(session: FormTestSession, form: Optional[str] = None, **extra) -> dict:
    """Common result: foreground check, dialog state, form state."""
    fg = session.foreground()
    modal = session.modal_state()
    # foreground_ok: the foreground rule held (Access in front only if allowed)
    allowed = bool(getattr(session, "allow_foreground", False))
    result = {"foreground_ok": allowed or not fg["is_own"], "dialog": modal if modal["open"] else None}
    if allowed:
        result["access_in_foreground"] = bool(fg["is_own"])
    if modal["open"] and _blocking(modal):
        result["hint"] = "answer the message box with msaccess_ui_pilot_dialog"
    menu = _open_menu(session)
    if menu:
        result["menu"] = menu.info()
        result.setdefault("hint", "a context menu is open: choose an entry or close it with msaccess_ui_pilot_menu")
    if form:
        state = session.call_with_timeout("form_state", lambda app: _form_state(app, form), 3.0)
        result["form_state"] = state.get("value") if state["status"] == "ok" else {
            "unavailable": state.get("error", state["status"])}
    result.update(extra)
    if not result["foreground_ok"]:
        result["error"] = ("Access is in the foreground although this session does not allow it, most likely "
                           "because the user clicked into Access or switched to it. Further input may land where "
                           "the user is working (e.g. no form active). To continue: put another window in front "
                           "and check the form state, or allow the foreground with session action 'front' "
                           "(or allow_foreground=true).")
    return result


# -- pace and cursor (screen recordings) -----------------------------------------------------------

_TEST_PACE = {"typing_delay": 0.01, "cursor_seconds": 0.6, "action_pause": 0.0}


def _pace_value(session: FormTestSession, name: str) -> float:
    """Value in use (base setting x speed); test speed for sessions without settings (test doubles)."""
    effective = getattr(session, "effective", None)
    return effective()[name] if callable(effective) else _TEST_PACE[name]


def _typing_delay(session: FormTestSession) -> float:
    return _pace_value(session, "typing_delay")


def _pause(session: FormTestSession) -> None:
    """Pause after a visible action, so a viewer sees its effect (pace)."""
    seconds = _pace_value(session, "action_pause")
    if seconds > 0:
        time.sleep(seconds)


CURSOR_NOT_IN_FRONT = ("show_cursor is on, but the Access window of the session is not in the foreground: the real "
                       "cursor would move over another window. Nothing was sent. Call session action 'front' "
                       "(if Windows refuses, bring Access to the front by hand) and check foreground_ok, "
                       "or turn show_cursor off with action 'configure'.")


class _NotInFront(RuntimeError):
    def __init__(self):
        super().__init__("Access lost the foreground during the action; the cursor was not moved and the "
                         "rest of the action was not sent. Check the form state, then bring Access to the front.")


def _cursor_guard(session: FormTestSession, form: Optional[str]) -> Optional[dict]:
    """A result instead of input when show_cursor is on and Access is not in front."""
    if getattr(session, "show_cursor", False) and not session.foreground()["is_own"]:
        return _result(session, form, error=CURSOR_NOT_IN_FRONT)
    return None


def _cursor_to(session: FormTestSession, hwnd: int, x: Optional[int] = None, y: Optional[int] = None) -> None:
    """With show_cursor: move the real cursor to client point (x, y) of hwnd,
    or to the window's center.  The click itself stays a window message.
    Raises _NotInFront instead of moving the cursor over another window."""
    if not getattr(session, "show_cursor", False):
        return
    if not session.foreground()["is_own"]:
        raise _NotInFront()
    sx, sy = w32.client_to_screen(hwnd, x, y) if x is not None else w32.window_center(hwnd)
    w32.move_cursor(sx, sy, _pace_value(session, "cursor_seconds"))


def _blocked_result(session: FormTestSession, form: Optional[str], exc: _Blocked, **extra) -> dict:
    return _result(session, form, blocked=str(exc), **extra)


DIALOG_OPEN_ERROR = ("a message box of the test instance is open; no input is sent until it is answered. "
                     "Read it in 'dialog' and answer it with msaccess_ui_pilot_dialog.")


MENU_OPEN_ERROR = ("a context menu of the test instance is open; no input is sent until an entry is chosen or the menu "
                   "is closed. Read it in 'menu' and use msaccess_ui_pilot_menu.")


def _popup_forms(app: Any, popup_hwnds: list) -> list:
    """Names of the open forms whose window is one of the acDialog popups."""
    names = []
    for i in range(app.Forms.Count):
        frm = app.Forms(i)
        if int(frm.Hwnd) in popup_hwnds:
            names.append(frm.Name)
    return names


def _dialog_guard(session: FormTestSession, form: Optional[str]) -> Optional[dict]:
    """A result instead of input when a message box or a context menu is open
    (input would go to the wrong window and COM calls that fire events would
    block).  While an acDialog form is open, only that form takes input."""
    modal = session.modal_state()
    if _blocking(modal):
        return _result(session, form, error=DIALOG_OPEN_ERROR)
    if _open_menu(session):
        return _result(session, form, error=MENU_OPEN_ERROR)
    if not modal["open"]:
        return None
    hwnds = [d["hwnd"] for d in modal["dialogs"] if d.get("class") == "OFormPopup"]
    state = session.call_with_timeout("popup forms", lambda app: _popup_forms(app, hwnds), 3.0)
    popups = state.get("value") or []
    if form is None or form in popups:
        return None
    return _result(session, form, error=f"the dialog form {', '.join(popups) or '?'} is open (acDialog): "
                                        "only it takes input until it is closed or hidden")


# -- msaccess_ui_pilot_session --------------------------------------------------------------------------

def cmd_session(action: str, open_path: Optional[str] = None, window_state: Optional[str] = None,
                restart: bool = False, attach_pid: Optional[int] = None, attach_path: Optional[str] = None,
                allow_foreground: Optional[bool] = None, typing_cps: Optional[float] = None,
                cursor_seconds: Optional[float] = None, action_pause: Optional[float] = None,
                speed: Optional[float] = None, show_cursor: Optional[bool] = None) -> dict:
    """start: own instance that opens open_path, or (attach_pid and/or
    attach_path) the running instance that the caller names.
    configure: change pace (base setting, speed) and cursor display.
    front: bring the session's Access window to the foreground."""
    global _session
    settings = {"typing_cps": typing_cps, "cursor_seconds": cursor_seconds, "action_pause": action_pause,
                "speed": speed, "show_cursor": show_cursor}
    if action == "start":
        attach = bool(attach_pid or attach_path)
        if attach and open_path:
            raise ValueError("pass either open_path (own instance) or attach_pid/attach_path, not both")
        if not attach and not open_path:
            raise ValueError("open_path (own instance) or attach_pid/attach_path is required to start")
        new = FormTestSession(window_state if attach else (window_state or "hidden"), allow_foreground)
        new.configure(**settings)  # invalid settings fail before Access starts
        if _session is not None and _session.running:
            if not restart:
                return {"error": "a form test session is already running", "pid": _session.pid,
                        "hint": "stop it first, or pass restart=true"}
            _session.stop()
        _reset_geometry()
        _pending.clear()
        if attach:
            _session = new.attach(attach_pid, attach_path)
            result = _result(_session, pid=_session.pid, attached=True, database=_session.source_path,
                             allow_foreground=_session.allow_foreground, settings=_session.settings())
        else:
            _session = new.start(open_path)
            time.sleep(SETTLE)
            result = _result(_session, pid=_session.pid, window_state=_session.window_state,
                             allow_foreground=_session.allow_foreground, settings=_session.settings(),
                             database=_session.source_path)
            if _session.warnings:
                result.setdefault("warnings", []).extend(_session.warnings)
            if _session.window_state == "front" and not _session.foreground()["is_own"]:
                result.setdefault("warnings", []).append(
                    "Windows did not bring Access to the front (foreground lock); bring it to the front by hand "
                    "if needed. Input works in any case.")
        if not result["dialog"]:
            forms = _session.call_with_timeout("open_forms", _open_forms, 3.0)
            result["open_forms"] = forms.get("value") if forms["status"] == "ok" else None
        return result
    if action == "stop":
        if _session is None or not _session.running:
            return {"stopped": False, "note": "no form test session running"}
        report = _session.stop()
        _reset_geometry()
        _pending.clear()
        _session = None
        return {"stopped": True, **report}
    if action == "configure":
        session = _require()
        return {"settings": session.configure(**settings)}
    if action == "front":
        session = _require()
        in_front = session.bring_to_front()
        result = _result(session, front=in_front, allow_foreground=True)
        if not in_front:
            result["error"] = ("Windows did not bring Access to the front; bring it to the front by hand "
                               "(Alt+Tab or a click). Input works in any case.")
        return result
    if action == "status":
        if _session is None or not _session.running:
            return {"running": False}
        extra = {"settings": _session.settings()} if hasattr(_session, "settings") else {}
        result = _result(_session, running=True, pid=_session.pid,
                         attached=bool(getattr(_session, "attached", False)),
                         window_state=_session.window_state, database=_session.source_path, **extra)
        if not result["dialog"]:
            forms = _session.call_with_timeout("open_forms", _open_forms, 3.0)
            result["open_forms"] = forms.get("value") if forms["status"] == "ok" else None
        return result
    raise ValueError(f"action must be start, stop, status, configure or front, got {action!r}")


# -- msaccess_ui_pilot_open -------------------------------------------------------------------------------

SIZE_TOLERANCE = 30  # twips: Access rounds InsideWidth/InsideHeight to whole pixels


def size_warning(requested: tuple[Optional[int], Optional[int]], actual: tuple[int, int]) -> Optional[str]:
    """Warning if the form did not get the requested (InsideWidth, InsideHeight); None or 0 = not requested.

    Access ignores both without an error when it shows forms as tabbed documents
    (database property UseMDIMode 0, the default of new databases): the form
    fills the Access window (found by experiment, Access 365)."""
    if all(not want or abs(want - have) <= SIZE_TOLERANCE for want, have in zip(requested, actual)):
        return None
    wanted = ", ".join(f"{name} {want}" for name, want in zip(("inside_width", "inside_height"), requested) if want)
    return (f"the form did not get the requested size ({wanted}): it is {actual[0]} x {actual[1]} twips inside. "
            "Access ignores the size when the database shows forms as tabbed documents, and it is not set in "
            "datasheet view. More or fewer rows can be visible than expected: bring a row into view with a "
            "prepare step (goto, sel_top).")


def cmd_open(form: str, action: str = "open", view: str = "form", where: Optional[str] = None,
                 open_args: Optional[str] = None, inside_width: Optional[int] = None,
                 inside_height: Optional[int] = None) -> dict:
    session = _require()
    guard = _dialog_guard(session, form)
    if guard:
        return guard
    if action == "close":
        def close(app):
            app.DoCmd.Close(AC_FORM, form, AC_SAVE_NO)
        try:
            _call(session, f"close {form}", close)
        except _Blocked as exc:
            return _blocked_result(session, None, exc)
        return _result(session, closed=form)
    if action != "open":
        raise ValueError(f"action must be open or close, got {action!r}")
    if view not in VIEWS:
        raise ValueError(f"view must be one of {sorted(VIEWS)}, got {view!r}")

    def open_form(app):
        app.DoCmd.OpenForm(form, VIEWS[view], "", where or "", AC_FORM_PROPERTY_SETTINGS, AC_WINDOW_NORMAL,
                           open_args)
        frm = app.Forms(form)
        if view == "form":
            if inside_width:
                frm.InsideWidth = int(inside_width)
            if inside_height:
                frm.InsideHeight = int(inside_height)
        if inside_width or inside_height:
            return size_warning((inside_width, inside_height), (frm.InsideWidth, frm.InsideHeight))
        return None

    try:
        warning = _call(session, f"open {form}", open_form)
    except _Blocked as exc:
        return _blocked_result(session, None, exc)
    _remember_detail_geometry(session, form)
    _pause(session)
    return _result(session, form, **({"warnings": [warning]} if warning else {}))


# -- msaccess_ui_pilot_prepare ------------------------------------------------------------------------------

def _target_form(app: Any, form: str, subform: Optional[str] = None) -> Any:
    """The form object of `form`, or of its subform path ('sfrItems' or 'sfrA.sfrB')."""
    frm = app.Forms(form)
    for name in (subform.split(".") if subform else []):
        frm = frm.Controls(name).Form
    return frm


def _set_focus(app: Any, form: str, path: str) -> None:
    """SetFocus on 'ctl' or 'sfrItems.ctl': Access needs the subform control
    focused before a control inside it."""
    frm = app.Forms(form)
    parts = path.split(".")
    for name in parts[:-1]:
        frm.Controls(name).SetFocus()
        frm = frm.Controls(name).Form
    frm.Controls(parts[-1]).SetFocus()


def _goto(app: Any, form: str, target, subform: Optional[str] = None) -> None:
    frm = _target_form(app, form, subform)
    if target == "new":
        if subform:
            _set_focus(app, form, subform)
            app.DoCmd.GoToRecord(AC_ACTIVE_DATA_OBJECT, "", AC_NEW_REC)
        else:
            app.DoCmd.GoToRecord(AC_DATA_FORM, form, AC_NEW_REC)
        return
    rs = frm.RecordsetClone
    if target == "last":
        rs.MoveLast()
    elif target == "first":
        rs.MoveFirst()
    else:
        position = int(target)
        if position < 1:
            raise ValueError(f"record position must be >= 1, got {position}")
        rs.AbsolutePosition = position - 1
    frm.Bookmark = rs.Bookmark


PREPARE_STEPS = ("goto", "focus", "value", "sel_top", "calibrate", "save")


def _validate_prepare_step(step: dict) -> tuple[str, Any]:
    if not isinstance(step, dict) or len(step) != 1:
        raise ValueError(f"each step must be an object with exactly one of {', '.join(PREPARE_STEPS)}: {step!r}")
    kind, arg = next(iter(step.items()))
    if kind not in PREPARE_STEPS:
        raise ValueError(f"unknown prepare step {kind!r} ({', '.join(PREPARE_STEPS)})")
    if kind == "value" and not isinstance(arg, dict):
        raise ValueError("value step needs an object {control: value}")
    if kind == "sel_top" and (not isinstance(arg, int) or arg < 1):
        raise ValueError("sel_top needs a record position >= 1")
    return kind, arg


def _prepare_fn(kind: str, arg: Any, form: str, subform: Optional[str], thread_id: int) -> Callable[[Any], Any]:
    prefix = f"{subform}." if subform else ""
    if kind == "goto":
        return lambda app: _goto(app, form, arg, subform)
    if kind == "focus":
        return lambda app: _set_focus(app, form, prefix + arg)
    if kind == "sel_top":
        def sel_top(app):
            _target_form(app, form, subform).SelTop = arg
        return sel_top
    if kind == "calibrate":
        return lambda app: _calibrate_grid(app, form, subform, arg, thread_id)
    if kind == "save":
        def save(app):
            frm = _target_form(app, form, subform)
            if frm.Dirty:
                frm.Dirty = False  # fires BeforeUpdate/AfterUpdate; may show a message box
        return save

    def set_values(app):
        for ctl, value in arg.items():
            _resolve(app, form, prefix + ctl)[1].Value = value
    return set_values


def cmd_prepare(form: str, steps: list, subform: Optional[str] = None) -> dict:
    """Preconditions; they may bypass events (Bookmark, SetFocus, SelTop, Value).

    subform: steps act on that subform ('sfrItems') instead of the main form."""
    session = _require()
    guard = _dialog_guard(session, form)
    if guard:
        return guard
    parsed = [_validate_prepare_step(s) for s in steps]
    done = []
    for kind, arg in parsed:
        try:
            value = _call(session, f"prepare {kind}", _prepare_fn(kind, arg, form, subform, session.thread_id))
        except _Blocked as exc:
            return _blocked_result(session, form, exc, steps_done=done)
        entry = {kind: arg}
        if kind == "calibrate":
            entry["grid"] = value
        done.append(entry)
    _remember_detail_geometry(session, form)
    return _result(session, form, steps_done=done, note="preconditions bypass events by design")


# -- geometry glue -------------------------------------------------------------------------------------

MAX_TYPED_TWIPS = 32767  # the typed size properties are Integer


def _twips(obj: Any, name: str) -> int:
    """Left, Top, Width or Height of a form, section or control in twips.  Forms
    can be larger than 32767 twips since Access 16.0.20430; the typed property
    then returns 32767 without an error, the Properties collection the full value."""
    value = getattr(obj, name)
    if value < MAX_TYPED_TWIPS:
        return value
    return int(obj.Properties(name).Value)


def _control_place(ctl: Any) -> tuple[int, int, int, int]:
    """Design position and size of a control in twips (left, top, width, height)."""
    return _twips(ctl, "Left"), _twips(ctl, "Top"), _twips(ctl, "Width"), _twips(ctl, "Height")


def _section_height(frm: Any, index: int) -> int:
    """Form.Section(index).Height -- a parametrized property, which pywin32 late
    binding would call as a method; invoke the property get explicitly."""
    import pythoncom
    import win32com.client

    ole = frm._oleobj_
    dispid = ole.GetIDsOfNames("Section")
    section = ole.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, True, index)
    return _twips(win32com.client.Dispatch(section), "Height")


def _parent_chain(hwnd: int) -> list[tuple[int, str]]:
    chain, current = [], hwnd
    while current:
        chain.append((current, w32.class_name(current)))
        current = w32.parent(current)
    return chain


# Continuous forms: (CurrentRecord, CurrentSectionTop) per form window, taken
# while the focus is in the detail section.  CurrentSectionTop refers to the
# section that has the focus, so with the focus in the header or footer the
# last detail geometry is used (valid as long as the form did not scroll).
_detail_geometry: dict[int, tuple[int, float]] = {}
# Datasheets: calibration per (form window, control name), see _calibrate_grid.
_grid_geometry: dict[tuple[int, str], dict] = {}


def _reset_geometry() -> None:
    _detail_geometry.clear()
    _grid_geometry.clear()


def choose_detail_geometry(in_detail: bool, live: tuple[int, float],
                           cached: Optional[tuple[int, float]]) -> tuple[tuple[int, float], bool]:
    """(geometry, from_cache).  Live values are only valid with the focus in the detail."""
    if in_detail:
        return live, False
    if cached is None:
        raise RuntimeError("the focus is in the form header/footer and the detail rows are not known yet: "
                           "click or focus a detail control first (CurrentSectionTop refers to the section "
                           "with the focus)")
    return cached, True


def _focus_in_detail(frm: Any) -> bool:
    try:
        return frm.ActiveControl.Section == 0
    except Exception:
        return True  # no active control: CurrentSectionTop is the detail's


def _detail_rows(frm: Any) -> tuple[int, float, bool]:
    hwnd = int(frm.Hwnd)
    in_detail = _focus_in_detail(frm)
    live = (frm.CurrentRecord, frm.CurrentSectionTop) if in_detail else (0, 0.0)
    (current, top), cached = choose_detail_geometry(in_detail, live, _detail_geometry.get(hwnd))
    if not cached:
        _detail_geometry[hwnd] = (current, top)
    return current, top, cached


def _remember_forms(app: Any, form: str) -> None:
    """Record the detail geometry of the form and its continuous subforms while
    their focus is in the detail section."""
    pending = [app.Forms(form)]
    while pending:
        frm = pending.pop()
        try:
            if frm.CurrentView != CURRENT_VIEW_DATASHEET and frm.DefaultView == DEFAULT_VIEW_CONTINUOUS \
                    and _focus_in_detail(frm):
                _detail_rows(frm)
            for i in range(frm.Controls.Count):
                ctl = frm.Controls(i)
                if ctl.ControlType == AC_SUBFORM:
                    pending.append(ctl.Form)
        except Exception:
            continue


def _remember_detail_geometry(session: FormTestSession, form: Optional[str]) -> None:
    if form and not _is_blocked(session):
        session.call_with_timeout("remember geometry", lambda app: _remember_forms(app, form), 3.0)


def _record_count(frm: Any) -> int:
    rs = frm.RecordsetClone
    if not rs.EOF:
        rs.MoveLast()
    return rs.RecordCount


def _calibrate_grid(app: Any, form: str, subform: Optional[str], control: str, thread_id: int) -> dict:
    """Measure where datasheet cells of a column are: the shared edit window
    (OKttbx) sits in the current cell; one record further gives the row pitch.
    Moves the focus and the current record (a precondition) and restores them."""
    frm = _target_form(app, form, subform)
    if frm.CurrentView != CURRENT_VIEW_DATASHEET:
        raise ValueError("calibrate is only needed for datasheets")
    hwnd = int(frm.Hwnd)
    grid = w32.find_child(hwnd, "OGrid")
    if not grid:
        raise RuntimeError("datasheet without OGrid window")
    path = f"{subform}.{control}" if subform else control
    current = frm.CurrentRecord
    count = _record_count(frm)
    if count < 2:
        raise RuntimeError("calibration needs at least two records")

    def edit_rect() -> tuple[int, int, int, int]:
        _set_focus(app, form, path)
        time.sleep(0.2)
        return w32.rect_in(w32.focus_window(thread_id), grid)

    rect = edit_rect()
    _goto(app, form, current + 1 if current < count else current - 1, subform)
    other = edit_rect()
    _goto(app, form, current, subform)
    _set_focus(app, form, path)
    pitch = abs(other[1] - rect[1])
    if pitch <= 0:
        raise RuntimeError("could not measure the row pitch")
    _grid_geometry[(hwnd, control)] = {"grid": grid, "edit_rect": rect, "row": current, "pitch": pitch,
                                       "height": w32.client_size(grid)[1]}
    return {"row": current, "pitch": pitch, "cell": list(rect)}


def _grid_clicks(app: Any, form: str, control: str, frm: Any, row) -> tuple[list, bool]:
    name = control.split(".")[-1]
    cal = _grid_geometry.get((int(frm.Hwnd), name))
    if cal is None:
        raise RuntimeError(f"datasheet column {name!r} is not calibrated: run msaccess_ui_pilot_prepare with "
                           f"[{{\"calibrate\": \"{name}\"}}] (and subform if needed) first, "
                           "or use msaccess_ui_pilot_keys (recommended for datasheets)")
    if row == "new":
        row = _record_count(frm) + 1
    row = row or frm.CurrentRecord
    x, y = geo.grid_cell_point(cal["edit_rect"], cal["pitch"], row, cal["row"])
    if not 0 <= y < cal["height"]:
        raise geo.RowNotVisible(f"row {row} is not visible in the datasheet (calibrate again after scrolling)")
    return [(cal["grid"], x, y)], False


def _focus_in_subform_path(app: Any, form: str, control: str) -> bool:
    """True if the focus already is inside the subform(s) of 'sfrA.sfrB.ctl'."""
    outer = app.Forms(form)
    for sub in control.split(".")[:-1]:
        try:
            if outer.ActiveControl.Name != sub:
                return False
        except Exception:
            return False
        outer = outer.Controls(sub).Form
    return True


def _enter_subform(app: Any, form: str, control: str) -> None:
    """Rows of a continuous or datasheet subform: a click on the subform's own
    window (OFormChild / OGrid) moves the record but not the focus.  So set the
    focus to the subform control before the click, if it is not inside yet."""
    if "." not in control or _focus_in_subform_path(app, form, control):
        return
    outer = app.Forms(form)
    for sub in control.split(".")[:-1]:
        outer.Controls(sub).SetFocus()
        outer = outer.Controls(sub).Form
    if not _focus_in_subform_path(app, form, control):
        raise RuntimeError(f"the focus did not move into the subform of {control}; nothing was clicked")


def _section_left(frm: Any) -> Optional[float]:
    try:
        return float(frm.CurrentSectionLeft)
    except Exception:  # noqa: BLE001 - then without horizontal scrolling
        return None


def _stretching(frm: Any, section: int) -> tuple[int, int]:
    """Number of controls of a section anchored to both sides (horizontally, vertically)."""
    horizontal = vertical = 0
    for i in range(frm.Controls.Count):
        ctl = frm.Controls(i)
        try:
            if ctl.Section == section:
                horizontal += ctl.HorizontalAnchor == AC_ANCHOR_BOTH
                vertical += ctl.VerticalAnchor == AC_ANCHOR_BOTH
        except Exception:  # noqa: BLE001 - control type without anchors
            continue
    return horizontal, vertical


def _control_at(frm: Any, hit: FormHitTest, x: int, y: int) -> Optional[str]:
    """Names of the control(s) with the rectangle that the hit test reports at a point."""
    rect = hit.rect_at(x, y)
    if rect is None:
        return None
    names = []
    for i in range(frm.Controls.Count):
        ctl = frm.Controls(i)
        try:
            if hit.control_rect(ctl) == rect:
                names.append(ctl.Name)
        except Exception:  # noqa: BLE001 - control without a location
            continue
    return " or ".join(names) or None


OUT_OF_VIEW = ("{control} is outside the visible part of the form and scrolling did not bring it into view; the "
               "click was sent anyway, but a user could not click there. Use a larger Access window or move the "
               "focus to the control first")


def _scroll_into_view(frm: Any, ctl: Any, hwnd: int, hit: FormHitTest) -> bool:
    """Scroll page by page, like with the scroll bars, until the center of the
    control is in the form window (single forms).  Fires no events; the focus stays."""
    width, height = w32.client_size(hwnd)
    for _ in range(MAX_SCROLL_PAGES):
        x, y, w, h = hit.control_rect(ctl)
        cx, cy = x + w // 2, y + h // 2
        if 0 <= cx < width and 0 <= cy < height:
            return True
        horizontal = not 0 <= cx < width
        w32.post_scroll_page(hwnd, horizontal, forward=(cx >= width) if horizontal else (cy >= height))
        end = time.monotonic() + 0.5
        while hit.control_rect(ctl) == (x, y, w, h):
            if time.monotonic() > end:
                return False  # at the end, or the form does not scroll
            time.sleep(0.02)
    return False


def _real_point(frm: Any, ctl: Any, hwnd: int, section: geo.Rect, dpi: int,
                x_frac: float, y_frac: float) -> Optional[tuple[int, int, bool]]:
    """Where a control of a single form, header or footer really is: scrolled,
    moved or stretched by anchoring; (x, y, in view).  None if Access does not
    tell (then the design position is used); ControlNotReachable if a user
    could not click it."""
    try:
        hit = FormHitTest(hwnd)
        design = hit.control_rect(ctl)
        checked = ctl.ControlType in FOCUSABLE and bool(ctl.Enabled) and bool(ctl.Visible)
        place, in_view = design, True
        if frm.DefaultView == DEFAULT_VIEW_CONTINUOUS:
            # header/footer: accLocation is shifted by the rows, it only identifies the control
            left, top = geo.control_point(section, _twips(ctl, "Left"), _twips(ctl, "Top"), 0, 0, dpi)
            scrolled = _section_left(frm)
            if scrolled is not None:
                left = geo.twips_to_px(scrolled + _twips(ctl, "Left"), dpi)
            place = (left, top, design[2], design[3])
        elif checked and design[2] > 0 and design[3] > 0:
            in_view = _scroll_into_view(frm, ctl, hwnd, hit)
            place = design = hit.control_rect(ctl)
        extra = (max(0, section[2] - geo.twips_to_px(_twips(frm, "Width"), dpi)),
                 max(0, section[3] - geo.twips_to_px(_section_height(frm, ctl.Section), dpi)))
    except Exception:  # noqa: BLE001 - no accessible object
        return None
    if design[2] <= 0 or design[3] <= 0:
        return None
    x, y = int(place[0] + place[2] * x_frac), int(place[1] + place[3] * y_frac)
    if not checked or not in_view:
        return x, y, in_view
    return *_surface_point(frm, ctl, hit, design, place, extra, x_frac, y_frac), True


def _surface_point(frm: Any, ctl: Any, hit: FormHitTest, design: geo.Rect, place: geo.Rect,
                   extra: tuple[int, int], x_frac: float, y_frac: float) -> tuple[int, int]:
    """Point where the hit test finds the control; it is expected at `place` and
    may be moved or stretched by up to `extra`."""
    x, y = int(place[0] + place[2] * x_frac), int(place[1] + place[3] * y_frac)
    stretched = any(extra) and (x_frac, y_frac) != (0.5, 0.5)  # e.g. the arrow of a stretched combo box
    if hit.rect_at(x, y) == design and not stretched:
        return x, y
    area = geo.find_control(hit.rect_at, design, extra, _stretching(frm, ctl.Section), place=place)
    if area is None:
        other = _control_at(frm, hit, x, y)
        raise geo.ControlNotReachable(
            f"{ctl.Name} cannot be clicked, nothing was sent: "
            + (f"{other} lies over it" if other else "it is covered, on another tab page or in a missing row")
            + ". A user could not click it either.")
    return int(area[0] + area[2] * x_frac), int(area[1] + area[3] * y_frac)


def _row_point(frm: Any, ctl: Any, hwnd: int, section: geo.Rect, dpi: int, x: int, y: int,
               x_frac: float, y_frac: float) -> tuple[int, int, bool]:
    """Where a detail control of a continuous form really is, in the row of the
    design point (x, y): (x, y, in view).  The rows keep their height, so the
    search stays inside the row; the reported rectangle is the same in every row."""
    if not section[0] <= x < section[0] + section[2]:
        return x, y, False  # scrolled out horizontally
    try:
        hit = FormHitTest(hwnd)
        design = hit.control_rect(ctl)
        if ctl.ControlType not in FOCUSABLE or not ctl.Enabled or not ctl.Visible or min(design[2:]) <= 0:
            return x, y, True
        extra = max(0, section[2] - geo.twips_to_px(_twips(frm, "Width"), dpi))
    except Exception:  # noqa: BLE001 - no accessible object
        return x, y, True
    place = (round(x - design[2] * x_frac), round(y - design[3] * y_frac), design[2], design[3])
    return *_surface_point(frm, ctl, hit, design, place, (extra, 0), x_frac, y_frac), True


def _click_plan(app: Any, form: str, control: str, row=None,
                x_frac: float = 0.5, y_frac: float = 0.5) -> dict:
    """Clicks needed for one user click on a control: [(window, x, y), ...] in
    client coordinates.  Normally one click on the outermost OForm window."""
    frm, ctl = _resolve(app, form, control)
    if frm.CurrentView == CURRENT_VIEW_DATASHEET:
        clicks, cached = _grid_clicks(app, form, control, frm, row)
        return {"clicks": clicks, "cached": cached, "enter": "." in control}
    hwnd = int(frm.Hwnd)
    dpi = w32.dpi_for_window(hwnd)
    sections = geo.classify_sections(
        (h, w32.rect_in(h, hwnd)) for h in w32.direct_children(hwnd, "OFormSub"))
    section = geo.section_name(ctl.Section)
    rect = sections[section][1]
    cached, in_view = False, True
    if section == "detail" and frm.DefaultView == DEFAULT_VIEW_CONTINUOUS:
        current, section_top, cached = _detail_rows(frm)
        if row == "new":
            row = _record_count(frm) + 1
        x, y = geo.continuous_row_point(
            rect, *_control_place(ctl), dpi,
            row=row or current, current_record=current, current_section_top=section_top,
            detail_height=_section_height(frm, 0), x_frac=x_frac, y_frac=y_frac,
            section_left=_section_left(frm))
        x, y, in_view = _row_point(frm, ctl, hwnd, rect, dpi, x, y, x_frac, y_frac)
        if "." in control:
            # continuous subform: the outer OForm would only bring the focus in
            plan = {"clicks": [(hwnd, x, y)], "cached": cached, "enter": True}
            if not in_view:
                plan["warning"] = OUT_OF_VIEW.format(control=control)
            return plan
    else:
        real = _real_point(frm, ctl, hwnd, rect, dpi, x_frac, y_frac)
        if real:
            x, y, in_view = real
        else:
            x, y = geo.control_point(rect, *_control_place(ctl), dpi, x_frac, y_frac)
    top = geo.outermost_form(_parent_chain(hwnd)) or hwnd
    if top != hwnd:
        x, y = w32.map_client_point(hwnd, top, x, y)
    plan = {"clicks": [(top, x, y)], "cached": cached}
    if not in_view:
        plan["warning"] = OUT_OF_VIEW.format(control=control)
    return plan


def _click_target(app: Any, form: str, control: str, row=None,
                  x_frac: float = 0.5, y_frac: float = 0.5) -> tuple[int, int, int]:
    """Single click target (combo boxes on normal forms)."""
    return _click_plan(app, form, control, row, x_frac, y_frac)["clicks"][-1]


AC_OPTION_GROUP = 107
AC_ANCHOR_BOTH = 2
MAX_SCROLL_PAGES = 20
TOGGLES = (105, 106, 122)  # option, check, toggle
FOCUSABLE = (104, 105, 106, 109, 110, 111, 122)  # button, option, check, text, list, combo, toggle


def _focus_missed(app: Any, form: str, control: str) -> Optional[str]:
    """Warning if a click on a focusable control left the focus elsewhere."""
    _, ctl = _resolve(app, form, control)
    if ctl.ControlType not in FOCUSABLE or not ctl.Enabled:
        return None
    try:
        active = app.Screen.ActiveControl.Name
    except Exception:
        active = None
    if active == ctl.Name:
        return None
    try:  # an option, check box or toggle in an option group: the focus stays on the group
        parent = ctl.Parent
        if parent.ControlType == AC_OPTION_GROUP and parent.Name == active:
            return None
    except Exception:  # noqa: BLE001 - no parent control (the form)
        pass
    return (f"the click did not move the focus to {control} (focus is on {active}). Seen when leaving "
            "a datasheet subform; move the focus with msaccess_ui_pilot_prepare "
            f"[{{\"focus\": \"{control.split('.')[-1]}\"}}] (fires Exit/update events) instead")


def _toggle_state(app: Any, form: str, control: str) -> Optional[dict]:
    """Value of a check box, option or toggle button (in an option group: of the
    group, with the value the control stands for); None for other controls."""
    _, ctl = _resolve(app, form, control)
    if ctl.ControlType not in TOGGLES:
        return None
    try:
        group = ctl.Parent
        if group.ControlType == AC_OPTION_GROUP:
            return {"value": _jsonable(group.Value), "option": _jsonable(ctl.OptionValue)}
    except Exception:  # noqa: BLE001 - no parent control (the form)
        pass
    return {"value": _jsonable(ctl.Value)}


def toggle_warning(control: str, before: dict, after: dict) -> Optional[str]:
    """Warning if a click did not switch a check box, option or toggle button."""
    if "option" in after:
        if after["value"] == after["option"]:
            return None  # chosen now, or was already
    elif before["value"] != after["value"]:
        return None
    return (f"the click did not change {control}: the value still is {after['value']!r}. It may be locked, or an "
            "event procedure refused or reset the value")


def _select_all(app: Any) -> Optional[str]:
    """Select the whole text of the active control (no events).  A click into a
    text box selects all while Access is hidden but places the caret while it
    is visible; this makes typing behave the same in both states."""
    try:
        ctl = app.Screen.ActiveControl
    except Exception:
        return None
    if ctl.ControlType not in TEXT_CONTROLS:
        return None
    ctl.SelStart = 0
    ctl.SelLength = len(ctl.Text or "")
    return ctl.Name


# -- records that were not saved -----------------------------------------------------------------------

UNSAVED_WARNING = ("record not saved: {form} still has unsaved changes and stayed on record {record}. "
                   "Probable cause: required field, validation rule, duplicate key or Cancel in "
                   "BeforeUpdate. Access shows no message for these in an automation instance.")
NAVIGATION_KEYS = ("tab", "enter", "down", "up", "pagedown", "pageup")


def _record_snapshot(app: Any, form: str) -> dict:
    """{form path: (dirty, current record)} of the form and its subforms, plus
    the active control ('__active__')."""
    snapshot = {}
    pending = [(app.Forms(form), form)]
    while pending:
        frm, path = pending.pop()
        try:
            if frm.CurrentView == CURRENT_VIEW_DESIGN:
                continue
            snapshot[path] = (_record_prop(frm, "Dirty"), _record_prop(frm, "CurrentRecord"))
            for i in range(frm.Controls.Count):
                ctl = frm.Controls(i)
                if ctl.ControlType == AC_SUBFORM:
                    pending.append((ctl.Form, f"{path}.{ctl.Name}"))
        except Exception:
            continue
    try:
        active = app.Screen.ActiveControl
        snapshot["__active__"] = (active.Name, active.ControlType)
    except Exception:
        snapshot["__active__"] = (None, None)
    return snapshot


def unsaved_warnings(before: dict, after: dict, leaving) -> list:
    """Warnings for forms that should have saved their record (`leaving`:
    callable(path, (dirty, current)) -> bool) but still are dirty on the same record."""
    warnings = []
    for path, state in before.items():
        if path == "__active__" or not state[0] or path not in after:
            continue
        dirty, current = after[path]
        if leaving(path, state) and dirty and current == state[1]:
            warnings.append(UNSAVED_WARNING.format(form=path, record=current))
    return warnings


def _snapshot(session: FormTestSession, form: Optional[str]) -> Optional[dict]:
    if not form or _is_blocked(session):
        return None
    try:
        return _call(session, "record snapshot", lambda app: _record_snapshot(app, form), timeout=3.0)
    except Exception:  # noqa: BLE001 - only used for warnings
        return None


def _toggle_snapshot(session: FormTestSession, form: str, control: str) -> Optional[dict]:
    if _is_blocked(session):
        return None
    try:
        return _call(session, "control value", lambda app: _toggle_state(app, form, control), timeout=3.0)
    except Exception:  # noqa: BLE001 - e.g. the click closed the form
        return None


def _click_leaving(form: str, control: str, row) -> Callable[[str, tuple], bool]:
    """A click leaves every dirty record outside the clicked (sub)form, and in
    the clicked form when it targets another row."""
    target = ".".join([form, *control.split(".")[:-1]])

    def leaving(path: str, state: tuple) -> bool:
        if path != target:
            return True
        return row is not None and row != state[1]
    return leaving


# -- msaccess_ui_pilot_click ----------------------------------------------------------------------------------

BUTTONS = ("left", "right")


def _wait_for_menu(session: FormTestSession) -> tuple[Optional[mnu.OpenMenu], Optional[str]]:
    """(menu or None, warning) after a right click."""
    end = time.monotonic() + MENU_WAIT
    while time.monotonic() < end and not _is_blocked(session):
        time.sleep(0.05)
    if not _is_blocked(session):
        try:  # served when the event procedures of the click have ended
            _call(session, "sync", lambda app: app.Eval("1"), timeout=3.0)
        except _Blocked:
            if not _is_blocked(session):
                return None, ("Access is still busy with the right click; a menu may open later: "
                              "read it with msaccess_ui_pilot_menu")
    menu = _open_menu(session)
    if menu:
        time.sleep(SETTLE)  # its entries may still be filled in
        menu = _open_menu(session)
    return menu, None


def cmd_click(form: str, control: str, double: bool = False, select_all: bool = True,
                  row=None, button: str = "left") -> dict:
    """Click a control like a user.  row: continuous form or datasheet record
    position (or 'new'); default the current record.  button 'right': the result
    has 'menu' with the entries of the context menu, or {'open': False}."""
    if button not in BUTTONS:
        raise ValueError(f"button must be one of {BUTTONS}, got {button!r}")
    right = button == "right"
    if right and double:
        raise ValueError("double works only with the left button")
    if row is not None and row != "new" and (not isinstance(row, int) or row < 1):
        raise ValueError("row must be a record position >= 1 or 'new'")
    session = _require()
    guard = _dialog_guard(session, form) or _cursor_guard(session, form)
    if guard:
        return guard
    try:
        plan = _call(session, "click plan", lambda app: _click_plan(app, form, control, row))
    except _Blocked as exc:
        return _blocked_result(session, form, exc)
    clicks = plan["clicks"]
    before = _snapshot(session, form)
    # another row is another record: its value is not the one read here
    toggle = _toggle_snapshot(session, form, control) if row is None and not double and not right else None
    done, fired = [], True
    session.restore_active()
    if plan.get("enter"):
        try:
            _call(session, "enter subform", lambda app: _enter_subform(app, form, control))
        except _Blocked as exc:
            return _blocked_result(session, form, exc)
    for index, (target, x, y) in enumerate(clicks):
        last = index == len(clicks) - 1
        _cursor_to(session, target, x, y)
        if right:
            w32.post_right_click(target, x, y)
        else:
            fired = _left_click(session, target, x, y, double=double and last)
        done.append({"window_class": w32.class_name(target), "point": [x, y]})
        if right or not _settle_and_sync(session):
            break
    extra = {"clicked": control, "clicks": done}
    if right:
        extra["button"] = button
        menu, busy = _wait_for_menu(session)
        extra["menu"] = menu.info() if menu else {"open": False}
    if plan["cached"]:
        extra["row_geometry"] = "cached (focus was in the header/footer)"
    if plan.get("warning"):
        extra["warnings"] = [plan["warning"]]
    if not fired:
        extra.setdefault("warnings", []).append(CLICK_SUPPRESSED.format(control=control))
    if right and busy:
        extra.setdefault("warnings", []).append(busy)
    if not _is_blocked(session):
        try:
            missed = _call(session, "focus check", lambda app: _focus_missed(app, form, control), timeout=3.0)
        except Exception:  # noqa: BLE001 - e.g. the click closed the form
            missed = None
        if missed:
            extra.setdefault("warnings", []).append(missed)
        switched = _toggle_snapshot(session, form, control) if toggle else None
        if switched:
            extra["value"] = {"before": toggle["value"], "after": switched["value"]}
            unchanged = toggle_warning(control, toggle, switched)
            if unchanged:
                extra.setdefault("warnings", []).append(unchanged)
        after = _snapshot(session, form)
        if before and after:
            unsaved = unsaved_warnings(before, after, _click_leaving(form, control, row))
            if unsaved:
                extra.setdefault("warnings", []).extend(unsaved)
    if select_all and not right and not _is_blocked(session):
        try:
            selected = _call(session, "select all", _select_all, timeout=3.0)
            if selected:
                extra["selected_all"] = selected
        except _Blocked:
            pass
    _remember_detail_geometry(session, form)
    _pause(session)
    return _result(session, form, **extra)


# -- msaccess_ui_pilot_keys -----------------------------------------------------------------------------------

def _validate_key_step(step: dict) -> tuple[str, Any]:
    if not isinstance(step, dict) or len(step) != 1:
        raise ValueError(f"each step must be an object with exactly one of chars, key: {step!r}")
    kind, arg = next(iter(step.items()))
    if kind == "chars":
        return kind, str(arg)
    if kind == "key":
        w32.resolve_key(arg)  # raises for unknown names
        return kind, arg
    raise ValueError(f"unknown key step {kind!r} (chars, key)")


def _active_form(app: Any) -> Optional[str]:
    """Name of the active form, None if no form is active (e.g. the focus is in
    the navigation pane or the ribbon)."""
    try:
        return app.Screen.ActiveForm.Name
    except Exception:  # noqa: BLE001 - Access raises when no form is active
        return None


def _form_not_active(session: FormTestSession, form: str) -> Optional[str]:
    """Error text if `form` is not the active form; keys would go elsewhere."""
    try:
        active = _call(session, "active form", _active_form, timeout=3.0)
    except _Blocked:
        return None  # a dialog blocks; the step loop reports it
    if active == form:
        return None
    where = f"the active form is {active}" if active else "no form is active (focus outside the forms)"
    return f"{form} is not the active form ({where}): no keys were sent. Open or activate {form} first."


def cmd_keys(steps: list, form: Optional[str] = None) -> dict:
    """Keys as window messages to the current focus window of Access.
    With form: before every step, check that it is the active form."""
    session = _require()
    guard = _dialog_guard(session, form)
    if guard:
        return guard
    parsed = [_validate_key_step(s) for s in steps]
    done, warnings = [], []
    for kind, arg in parsed:
        if _is_blocked(session):
            break
        if form:
            problem = _form_not_active(session, form)
            if problem:
                extra = {"steps_done": done, "steps_skipped": len(parsed) - len(done)}
                if warnings:
                    extra["warnings"] = warnings
                return _result(session, None, error=problem, **extra)
        target = session.focus_window()  # read again before every step: OKttbx moves
        navigation = kind == "key" and str(arg).lower() in NAVIGATION_KEYS
        before = _snapshot(session, form) if navigation else None
        if kind == "chars":
            w32.post_chars(target, arg, delay=_typing_delay(session))
        else:
            w32.post_key(target, arg, delay=_typing_delay(session))
            if str(arg).lower() == "delete":
                warnings.append(DELETE_WARNING)
        done.append({kind: arg, "window_class": w32.class_name(target)})
        if not _settle_and_sync(session):
            break
        _pause(session)
        after = _snapshot(session, form) if before else None
        if before and after and before["__active__"] == after["__active__"] \
                and before["__active__"][1] != AC_COMMAND_BUTTON:
            # the key had no visible effect on a dirty record: its save was refused
            warnings.extend(unsaved_warnings(before, after, lambda path, state: True))
    extra = {"steps_done": done}
    if len(done) < len(parsed):
        extra["steps_skipped"] = len(parsed) - len(done)
    if warnings:
        extra["warnings"] = warnings
    _remember_detail_geometry(session, form)
    return _result(session, form, **extra)


# -- msaccess_ui_pilot_combo ----------------------------------------------------------------------------------

def _visible_rows(app: Any, form: str, control: str) -> int:
    _, ctl = _resolve(app, form, control)
    rows = min(int(ctl.ListRows), int(ctl.ListCount))
    return rows


def cmd_combo(form: str, control: str, row: Optional[int] = None, text: Optional[str] = None) -> dict:
    """Choose a combo box entry: by row (0-based, mouse click into the opened
    list) or by text (typed, then Enter)."""
    if (row is None) == (text is None):
        raise ValueError("pass exactly one of row (0-based list row) or text")
    session = _require()
    guard = _dialog_guard(session, form) or _cursor_guard(session, form)
    if guard:
        return guard
    try:
        target, x, y = _call(session, "combo target",
                             lambda app: _click_target(app, form, control, None, x_frac=0.5))
        known = frozenset(wd["hwnd"] for wd in w32.top_windows(session.pid))
        session.restore_active()
        if text is not None:
            _cursor_to(session, target, x, y)
            _left_click(session, target, x, y)
            if not _settle_and_sync(session):
                return _result(session, form, chosen=None)
            _call(session, "select all", _select_all, timeout=3.0)
            focus = session.focus_window()
            w32.post_chars(focus, text, delay=_typing_delay(session))
            _settle_and_sync(session)
            w32.post_key(session.focus_window(), "enter", delay=_typing_delay(session))
            _settle_and_sync(session)
            _pause(session)
            return _result(session, form, chosen={"text": text})

        visible = _call(session, "combo rows", lambda app: _visible_rows(app, form, control))
        column_heads = _call(session, "column heads",
                             lambda app: bool(_resolve(app, form, control)[1].ColumnHeads))
        if not 0 <= row < visible:
            raise ValueError(f"row {row} is not in the visible list (0..{visible - 1}); use text instead")
        arrow_target, ax, ay = _call(session, "combo arrow",
                                     lambda app: _click_target(app, form, control, None, x_frac=0.97))
    except _Blocked as exc:
        return _blocked_result(session, form, exc)
    _cursor_to(session, arrow_target, ax, ay)
    _left_click(session, arrow_target, ax, ay)
    popup = None
    end = time.monotonic() + 2.0
    while popup is None and time.monotonic() < end:
        popup = next((wd for wd in w32.top_windows(session.pid)
                      if wd["class"] == "ODCombo" and wd["hwnd"] not in known), None)
        if popup is None:
            time.sleep(0.05)
    if popup is None:
        return _result(session, form, error="the combo list did not open")
    grid = w32.find_child(popup["hwnd"], "OGrid")
    if not grid:
        return _result(session, form, error="combo list without OGrid window")
    width, height = w32.client_size(grid)
    slots = visible + (1 if column_heads else 0)
    row_height = height / slots
    slot = row + (1 if column_heads else 0)
    gx, gy = width // 2, int(row_height * slot + row_height / 2)
    _cursor_to(session, grid, gx, gy)
    _left_click(session, grid, gx, gy)
    _settle_and_sync(session)
    _pause(session)
    return _result(session, form, chosen={"row": row})


# -- msaccess_ui_pilot_state ------------------------------------------------------------------------------------

def _control_props(ctl: Any, properties) -> dict:
    values = {}
    for prop in properties:
        try:
            values[prop] = _jsonable(getattr(ctl, prop))
        except Exception:
            values[prop] = None
    return values


def _read_state(app: Any, form: str, controls: Optional[list], properties, saved_record: bool,
                subform: Optional[str] = None) -> dict:
    frm = _target_form(app, form, subform)
    state = _frm_state(frm, f"{form}.{subform}" if subform else form)
    try:
        state["record_count"] = _record_count(frm)
    except Exception:
        state["record_count"] = None
    if controls is None:
        names = [frm.Controls(i).Name for i in range(frm.Controls.Count)]
    else:
        names = controls
    prefix = f"{subform}." if subform else ""
    out = {}
    for name in names:
        try:
            _, ctl = _resolve(app, form, prefix + name)
        except Exception as exc:  # noqa: BLE001 - report per control
            out[name] = {"error": str(exc)[:200]}
            continue
        props = list(properties)
        if controls is None and ctl.ControlType in (AC_LABEL, AC_COMMAND_BUTTON):
            props = ["Caption", "Enabled", "Visible"] if ctl.ControlType == AC_COMMAND_BUTTON else ["Caption"]
        out[name] = _control_props(ctl, props)
    state["controls"] = out
    if saved_record and _record_prop(frm, "NewRecord") is False:  # not for a new record or an unbound form
        rs = frm.RecordsetClone
        rs.Bookmark = frm.Bookmark
        state["saved_record"] = {rs.Fields(i).Name: _jsonable(rs.Fields(i).Value)
                                 for i in range(rs.Fields.Count)}
    return state


def cmd_state(form: str, controls: Optional[list] = None, properties: Optional[list] = None,
                  saved_record: bool = False, subform: Optional[str] = None) -> dict:
    """Read form and control state (works while a dialog is open).

    subform: read that subform ('sfrItems'); control names are then relative to it."""
    session = _require()
    props = tuple(properties) if properties else DEFAULT_PROPERTIES
    try:
        state = _call(session, "state",
                      lambda app: _read_state(app, form, controls, props, saved_record, subform))
    except _Blocked as exc:
        return _blocked_result(session, None, exc)
    result = _result(session, None)
    result["form_state"] = state
    return result


# -- msaccess_ui_pilot_dialog -----------------------------------------------------------------------------------

BUTTON_IDS = {"ok": 1, "cancel": 2, "abort": 3, "retry": 4, "ignore": 5, "yes": 6, "no": 7}
EM_SETSEL = 0x00B1


def choose_button(buttons: list, button) -> dict:
    """The dialog button for a name ('yes' or 'IDYES'), a control id (6) or a caption ('&Ja' / 'Ja').

    Captions are localized; names map to the standard ids.  A vbOKOnly box has
    a single button with id 2 (IDCANCEL), so 'ok' also matches a lone button."""
    if not buttons:
        raise ValueError("the dialog has no buttons")
    if isinstance(button, int):
        match = [b for b in buttons if b["id"] == button]
    else:
        wanted = str(button).strip().lower()
        if wanted.startswith("id") and wanted[2:] in BUTTON_IDS:
            wanted = wanted[2:]  # 'IDYES' as listed by the dialog info
        match = []
        if wanted in BUTTON_IDS:
            match = [b for b in buttons if b["id"] == BUTTON_IDS[wanted]]
            if not match and wanted == "ok" and len(buttons) == 1:
                match = buttons
        if not match:
            match = [b for b in buttons if b["text"].replace("&", "").strip().lower() == wanted]
    if not match:
        offered = ", ".join(f"{b['name']} (id {b['id']}, '{b['text']}')" for b in buttons)
        raise ValueError(f"no button {button!r} in the dialog; it offers: {offered}")
    return match[0]


def _pending_report(wait: float) -> list:
    """Results of calls that were blocked by a dialog and have finished since."""
    end = time.monotonic() + wait
    while _pending and time.monotonic() < end and not all(c.done for c in _pending):
        time.sleep(0.05)
    report = []
    for call in list(_pending):
        if call.done:
            _pending.remove(call)
            report.append(dict(call.result))
    if _pending:
        report.extend({"call": c.label, "status": "still pending"} for c in _pending)
    return report


def cmd_dialog(action: str = "read", button=None, text: Optional[str] = None,
                   wait: float = 0.0, form: Optional[str] = None) -> dict:
    """Read or answer the message box (MsgBox, InputBox) of the test instance.

    read: open dialogs; wait = seconds to wait for one to appear.
    answer: press `button` (yes/no/ok/cancel/abort/retry/ignore, an id or the
    caption); `text` is typed into the InputBox field first.  Reports whether
    the dialog closed, a following dialog, and calls the dialog had blocked."""
    session = _require()
    if action == "read":
        if wait > 0:
            session.wait_for_modal(wait)
        return _result(session, form, pending=[{"call": c.label, "done": c.done} for c in _pending])
    if action != "answer":
        raise ValueError("action must be 'read' or 'answer'")
    if button is None:
        raise ValueError("answer needs button (yes, no, ok, cancel, ... or an id)")
    boxes = [d for d in session.modal_state()["dialogs"] if d.get("class") == "#32770"]
    if not boxes:
        return _result(session, form, error="no message box is open (acDialog forms are answered with "
                                            "the form tools: msaccess_ui_pilot_click/keys)")
    guard = _cursor_guard(session, form)
    if guard:
        return guard
    box = boxes[0]
    chosen = choose_button(box["buttons"], button)
    if text is not None:
        if not box["edits"]:
            raise ValueError("text given, but the dialog has no input field")
        edit = box["edits"][0]["hwnd"]
        _cursor_to(session, edit)
        w32.post(edit, EM_SETSEL, 0, -1)
        w32.post_chars(edit, text, delay=_typing_delay(session))
        time.sleep(SETTLE)
        _pause(session)
    _cursor_to(session, chosen["hwnd"])
    w32.click_dialog_button(chosen["hwnd"])
    end = time.monotonic() + 3.0
    closed = False
    while time.monotonic() < end:
        if box["hwnd"] not in {w["hwnd"] for w in w32.modal_windows(session.pid)}:
            closed = True
            break
        time.sleep(0.05)
    time.sleep(SETTLE)
    extra = {"answered": {"title": box["title"], "button": chosen["name"], "id": chosen["id"],
                          "text": chosen["text"]}, "dialog_closed": closed,
             "pending_calls": _pending_report(1.0)}
    if closed and _settle_and_sync(session):
        _remember_detail_geometry(session, form)
    _pause(session)
    return _result(session, form, **extra)


# -- msaccess_ui_pilot_menu -------------------------------------------------------------------------------------

def cmd_menu(action: str = "read", text: Optional[str] = None, form: Optional[str] = None) -> dict:
    """Read, use or close the open context menu (opened with cmd_click, button='right').

    read: its entries.  choose: the entry with this text, with Down and Enter as
    window messages to the menu; Enter is sent only when the entry is marked.
    close: Escape."""
    if action not in ("read", "choose", "close"):
        raise ValueError(f"action must be read, choose or close, got {action!r}")
    if (action == "choose") != bool(text):
        raise ValueError("choose needs text (the entry); read and close take none")
    session = _require()
    if _blocking(session.modal_state()):
        return _result(session, form, error=DIALOG_OPEN_ERROR)
    menu = _open_menu(session)
    if menu is None:
        extra = {"menu": {"open": False}}
        if action == "choose":
            extra["error"] = "no context menu is open: open it with msaccess_ui_pilot_click and button='right'"
        return _result(session, form, **extra)
    if action == "read":
        return _result(session, form)
    if action == "close":
        if not mnu.close_menu(session.pid):
            return _result(session, form, error="the menu did not close")
        _settle_and_sync(session)
        return _result(session, form, menu_closed=True)
    menu = mnu.menu_with_entry(session.pid, menu, text)
    index = mnu.choose_entry(menu.entries, text)
    if not mnu.mark_entry(session.pid, menu, index):
        return _result(session, form, error=f"the menu entry {menu.entries[index]['text']!r} could not be marked "
                                            "(the menu closed or changed, or the mouse pointer keeps moving on "
                                            "it); nothing was chosen")
    w32.post_key_down(menu.target, "enter")
    if not mnu.wait_closed(menu, 3.0):
        return _result(session, form, error="the menu is still open after Enter; the entry was probably not run")
    if _settle_and_sync(session):
        _remember_detail_geometry(session, form)
    _pause(session)
    return _result(session, form, chosen={"text": menu.entries[index]["text"], "by": "keyboard (Down, Enter)"},
                   menu_closed=True)


# -- command table (MCP tools and command line) ---------------------------------------------------------

COMMANDS: dict[str, Callable[..., dict]] = {
    "session": cmd_session,
    "open": cmd_open,
    "prepare": cmd_prepare,
    "click": cmd_click,
    "keys": cmd_keys,
    "combo": cmd_combo,
    "state": cmd_state,
    "dialog": cmd_dialog,
    "menu": cmd_menu,
}
