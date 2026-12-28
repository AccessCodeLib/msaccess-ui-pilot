"""
Tests for msaccess_ui_pilot.actions without Access.

The session is replaced by a fake that runs "COM" calls inline; window
messages are captured instead of posted.

Run with:
    python -m pytest tests/test_tools.py
"""

import asyncio
import datetime
import sys
import types
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from msaccess_ui_pilot import actions as ft  # noqa: E402

FORM_TOOLS = {"msaccess_ui_pilot_session", "msaccess_ui_pilot_open", "msaccess_ui_pilot_prepare", "msaccess_ui_pilot_click",
              "msaccess_ui_pilot_keys", "msaccess_ui_pilot_combo", "msaccess_ui_pilot_state", "msaccess_ui_pilot_dialog",
              "msaccess_ui_pilot_menu"}


class _Form:
    Name = "frmOrders"
    Dirty = False
    NewRecord = False
    CurrentRecord = 1

    class ActiveControl:
        Name = "txtCustomer"


class _Screen:
    class ActiveForm:
        Name = "frmOrders"


class _App:
    Screen = _Screen

    def __init__(self):
        self.evals = 0

    def Forms(self, name):
        return _Form()

    def Eval(self, expr):
        self.evals += 1
        return 1


class _FakeSession:
    def __init__(self):
        self.running = True
        self.pid = 4711
        self.modal = False
        self.app = _App()
        self.focus_calls = 0
        self.stopped = False
        self.thread_id = 77
        self.click_suppressed = False

    def modal_state(self):
        return {"open": self.modal, "main_enabled": not self.modal,
                "dialogs": [{"title": "frmOrders", "texts": ["Save?"]}] if self.modal else []}

    def foreground(self):
        return {"is_own": False, "process": "editor.exe"}

    def call_with_timeout(self, label, fn, timeout=5.0):
        try:
            return {"status": "ok", "value": fn(self.app)}
        except Exception as exc:  # noqa: BLE001
            return {"status": "error", "error": str(exc)}

    def focus_window(self):
        self.focus_calls += 1
        return 100 + self.focus_calls

    def restore_active(self):
        return False

    def stop(self):
        self.stopped = True
        self.running = False
        return {"pid": self.pid}


@pytest.fixture
def session(monkeypatch):
    fake = _FakeSession()
    monkeypatch.setattr(ft, "_session", fake)
    monkeypatch.setattr(ft, "SETTLE", 0)
    return fake


@pytest.fixture
def posted(monkeypatch):
    sent = []
    monkeypatch.setattr(ft.w32, "post_chars", lambda hwnd, text, delay=0.01: sent.append(("chars", hwnd, text)))
    monkeypatch.setattr(ft.w32, "post_key", lambda hwnd, key, delay=0.01: sent.append(("key", hwnd, key)))
    monkeypatch.setattr(ft, "_left_click",
                        lambda session, hwnd, x, y, double=False: sent.append(("click", hwnd, x, y)) or True)
    monkeypatch.setattr(ft.w32, "class_name", lambda hwnd: "OKttbx")
    return sent


@pytest.mark.parametrize("double, waits, dialog, expected", [
    (False, False, False, ["down"]),
    (False, True, False, ["down", "up"]),
    (True, False, False, ["down", "dblclk"]),
    (True, True, False, ["down", "up", "dblclk", "up"]),
    (True, True, True, ["down"]),  # the click opened a message box
])
def test_left_click_releases_only_if_access_waits(session, monkeypatch, double, waits, dialog, expected):
    sent = []
    monkeypatch.setattr(ft, "_settle_and_sync", lambda session: not dialog)
    monkeypatch.setattr(ft.w32, "is_window", lambda hwnd: True)
    monkeypatch.setattr(ft.w32, "is_visible", lambda hwnd: True)
    monkeypatch.setattr(ft.w32, "needs_left_up", lambda hwnd: waits)
    monkeypatch.setattr(ft.w32, "post_left_down",
                        lambda hwnd, x, y, double=False: sent.append("dblclk" if double else "down"))
    monkeypatch.setattr(ft.w32, "post_left_up", lambda hwnd, x, y: sent.append("up"))
    assert ft._left_click(session, 9, 10, 20, double=double) is True
    assert sent == expected


def test_suppressed_click_after_a_hidden_double_click_is_reported(session, monkeypatch):
    waits = {"text": True, "button": False}
    monkeypatch.setattr(ft, "_settle_and_sync", lambda session: True)
    monkeypatch.setattr(ft.w32, "is_window", lambda hwnd: True)
    monkeypatch.setattr(ft.w32, "is_visible", lambda hwnd: False)
    monkeypatch.setattr(ft.w32, "needs_left_up", waits.get)
    monkeypatch.setattr(ft.w32, "post_left_down", lambda hwnd, x, y, double=False: None)
    monkeypatch.setattr(ft.w32, "post_left_up", lambda hwnd, x, y: None)
    assert ft._left_click(session, "text", 1, 1, double=True) is True
    assert ft._left_click(session, "text", 1, 1) is False  # until another kind of control is clicked
    assert ft._left_click(session, "button", 1, 1) is True
    assert ft._left_click(session, "text", 1, 1) is True


@pytest.mark.parametrize("call", [
    lambda: ft.cmd_open("frmOrders"),
    lambda: ft.cmd_prepare("frmOrders", [{"goto": 1}]),
    lambda: ft.cmd_click("frmOrders", "txtCustomer"),
    lambda: ft.cmd_keys([{"chars": "a"}]),
    lambda: ft.cmd_combo("frmOrders", "cboStatus", text="Open"),
    lambda: ft.cmd_state("frmOrders"),
])
def test_tools_need_a_session(monkeypatch, call):
    monkeypatch.setattr(ft, "_session", None)
    with pytest.raises(RuntimeError, match="no form test session"):
        call()


def test_second_start_needs_restart(session):
    result = ft.cmd_session("start", open_path="x.accdb")
    assert "already running" in result["error"]
    assert not session.stopped


def test_stop_and_status(session):
    assert ft.cmd_session("stop") == {"stopped": True, "pid": 4711}
    assert ft.cmd_session("status") == {"running": False}


def test_unknown_action(session):
    with pytest.raises(ValueError):
        ft.cmd_session("pause")


def test_start_needs_open_path(monkeypatch):
    monkeypatch.setattr(ft, "_session", None)
    with pytest.raises(ValueError, match="open_path"):
        ft.cmd_session("start")


@pytest.mark.parametrize("requested, actual, warns", [
    ((6000, 3400), (6000, 3398), False),  # rounded to pixels
    ((6000, 3400), (18938, 10523), True),
    ((6000, None), (6000, 10523), False),
    ((None, 3400), (18938, 10523), True),
    ((None, None), (18938, 10523), False),
])
def test_size_warning(requested, actual, warns):
    warning = ft.size_warning(requested, actual)
    assert (warning is not None) == warns
    if warns:
        assert "18938 x 10523" in warning and "None" not in warning


@pytest.mark.parametrize("fixed", [True, False])
def test_open_reports_an_ignored_size(session, monkeypatch, fixed):
    class Sized(_Form):
        def __setattr__(self, name, value):
            if not fixed:
                object.__setattr__(self, name, value)

        InsideWidth, InsideHeight = 18938, 10523

    form = Sized()
    monkeypatch.setattr(session.app, "Forms", lambda name: form)
    monkeypatch.setattr(session.app, "DoCmd", types.SimpleNamespace(OpenForm=lambda *args: None), raising=False)
    monkeypatch.setattr(ft, "_remember_detail_geometry", lambda *args: None)
    opened = ft.cmd_open("frmOrders", inside_width=6000, inside_height=3400)
    assert opened.get("error") is None
    assert bool(opened.get("warnings")) == fixed
    assert "warnings" not in ft.cmd_open("frmOrders")


def test_keys_reread_focus_window_before_every_step(session, posted):
    result = ft.cmd_keys([{"chars": "Ann"}, {"key": "tab"}], form="frmOrders")
    assert posted == [("chars", 101, "Ann"), ("key", 102, "tab")]
    assert result["foreground_ok"] is True
    assert result["form_state"]["active_control"] == "txtCustomer"
    assert session.app.evals == 2  # one sync per step


def test_delete_key_warns(session, posted):
    result = ft.cmd_keys([{"key": "delete"}])
    assert result["warnings"] == [ft.DELETE_WARNING]


def test_no_input_while_a_dialog_is_open(session, posted):
    session.modal = True
    result = ft.cmd_keys([{"chars": "Ann"}])
    assert posted == []
    assert result["dialog"]["dialogs"][0]["texts"] == ["Save?"]
    assert "message box" in result["error"]


def test_keys_stop_when_a_dialog_appears(session, posted, monkeypatch):
    calls = {"n": 0}

    def modal_after_first_post():
        calls["n"] += 1
        open_ = bool(posted)
        return {"open": open_, "main_enabled": not open_, "dialogs": []}

    monkeypatch.setattr(session, "modal_state", modal_after_first_post)
    result = ft.cmd_keys([{"key": "enter"}, {"chars": "x"}])
    assert len(posted) == 1
    assert result["steps_skipped"] == 1


@pytest.mark.parametrize("steps", [[{"chars": "a", "key": "tab"}], ["tab"], [{"press": "tab"}], [{"key": "hyper"}]])
def test_invalid_key_steps(session, posted, steps):
    with pytest.raises(ValueError):
        ft.cmd_keys(steps)
    assert posted == []


@pytest.mark.parametrize("steps", [[{"goto": 1, "focus": "x"}], [{"jump": 1}], [{"value": "x"}]])
def test_invalid_prepare_steps(session, steps):
    with pytest.raises(ValueError):
        ft.cmd_prepare("frmOrders", steps)


@pytest.mark.parametrize("kwargs", [{}, {"row": 1, "text": "Open"}])
def test_combo_needs_row_or_text(session, kwargs):
    with pytest.raises(ValueError, match="exactly one"):
        ft.cmd_combo("frmOrders", "cboStatus", **kwargs)


def test_jsonable():
    assert ft._jsonable(datetime.datetime(2026, 12, 18, 9, 30)) == "2026-12-18T09:30:00"
    assert ft._jsonable(3) == 3
    assert ft._jsonable(object()).startswith("<object")


def test_shutdown_stops_the_session(session):
    ft.shutdown_session()
    assert session.stopped
    assert ft._session is None


def test_commands_match_the_tools():
    from msaccess_ui_pilot.mcp_server import PREFIX, TOOLS

    assert {t.name for t in TOOLS} == FORM_TOOLS
    assert {PREFIX + name for name in ft.COMMANDS} == FORM_TOOLS


# -- phase 3: continuous forms, datasheets, subforms -----------------------------------------

def test_detail_geometry_live_when_focus_in_detail():
    assert ft.choose_detail_geometry(True, (3, 1005.0), (1, 600.0)) == ((3, 1005.0), False)


def test_detail_geometry_cached_when_focus_in_header():
    """CurrentSectionTop refers to the section with the focus: use the last detail values."""
    assert ft.choose_detail_geometry(False, (0, 0.0), (1, 600.0)) == ((1, 600.0), True)


def test_detail_geometry_unknown_in_header():
    with pytest.raises(RuntimeError, match="header/footer"):
        ft.choose_detail_geometry(False, (0, 0.0), None)


@pytest.mark.parametrize("steps", [[{"sel_top": 0}], [{"sel_top": "20"}]])
def test_invalid_sel_top(session, steps):
    with pytest.raises(ValueError, match="sel_top"):
        ft.cmd_prepare("frmOrders", steps)


@pytest.mark.parametrize("row", [0, -1, "last", 2.5])
def test_invalid_click_row(session, row):
    with pytest.raises(ValueError, match="row"):
        ft.cmd_click("frmOrders", "txtName", row=row)


def test_datasheet_click_needs_calibration(monkeypatch):
    monkeypatch.setattr(ft, "_grid_geometry", {})
    frm = types.SimpleNamespace(Hwnd=500, CurrentRecord=1)
    with pytest.raises(RuntimeError, match="calibrate"):
        ft._grid_clicks(None, "frmItemsDS", "txtName", frm, 3)


def test_datasheet_click_uses_calibration(monkeypatch):
    monkeypatch.setattr(ft, "_grid_geometry", {(500, "txtName"): {
        "grid": 600, "edit_rect": (100, 50, 80, 20), "row": 1, "pitch": 22, "height": 300}})
    frm = types.SimpleNamespace(Hwnd=500, CurrentRecord=1)
    clicks, _ = ft._grid_clicks(None, "frmItemsDS", "txtName", frm, 3)
    assert clicks == [(600, 140, 50 + 44 + 10)]


def test_datasheet_row_outside_view(monkeypatch):
    monkeypatch.setattr(ft, "_grid_geometry", {(500, "txtName"): {
        "grid": 600, "edit_rect": (100, 50, 80, 20), "row": 1, "pitch": 22, "height": 300}})
    frm = types.SimpleNamespace(Hwnd=500, CurrentRecord=1)
    with pytest.raises(ft.geo.RowNotVisible):
        ft._grid_clicks(None, "frmItemsDS", "txtName", frm, 30)


class _Outer:
    """Main form with one subform control; SetFocus moves the focus unless refused."""
    def __init__(self, active, refused=False):
        self.ActiveControl = types.SimpleNamespace(Name=active)
        self.focused, self.refused = [], refused

    def Controls(self, name):
        def set_focus():
            self.focused.append(name)
            if not self.refused:
                self.ActiveControl.Name = name

        return types.SimpleNamespace(SetFocus=set_focus, Form=types.SimpleNamespace())


@pytest.mark.parametrize("active, control, focused", [
    ("txtCustomer", "sfrItems.txtName", ["sfrItems"]),
    ("sfrItems", "sfrItems.txtName", []),  # already inside
    ("txtCustomer", "txtCustomer", []),
])
def test_enter_subform(active, control, focused):
    main = _Outer(active)
    ft._enter_subform(types.SimpleNamespace(Forms=lambda name: main), "frmOrders", control)
    assert main.focused == focused


def test_no_click_if_the_subform_does_not_get_the_focus(session, posted, monkeypatch):
    main = _Outer("txtCustomer", refused=True)
    monkeypatch.setattr(ft, "_click_plan", lambda *args: {"clicks": [(1, 5, 6)], "cached": False, "enter": True})
    monkeypatch.setattr(session, "app", types.SimpleNamespace(Forms=lambda name: main))
    with pytest.raises(RuntimeError, match="did not move into the subform.*nothing was clicked"):
        ft.cmd_click("frmOrders", "sfrItems.chkDone")
    assert posted == []


@pytest.mark.parametrize("active, ctype, expected", [
    ("txtName", 109, None),          # focus arrived
    ("txtCustomer", 109, "did not move the focus"),
    ("txtCustomer", 100, None),      # label: cannot take the focus
])
def test_focus_missed(monkeypatch, active, ctype, expected):
    ctl = types.SimpleNamespace(Name="txtName", ControlType=ctype, Enabled=True)
    monkeypatch.setattr(ft, "_resolve", lambda app, form, path: (None, ctl))
    app = types.SimpleNamespace(Screen=types.SimpleNamespace(ActiveControl=types.SimpleNamespace(Name=active)))
    warning = ft._focus_missed(app, "frmOrders", "sfrItemsDS.txtName")
    assert (warning is None) if expected is None else (expected in warning)


@pytest.mark.parametrize("active, expected", [("fraView", None), ("txtCustomer", "did not move the focus")])
def test_focus_on_the_option_group_is_no_miss(monkeypatch, active, expected):
    group = types.SimpleNamespace(Name="fraView", ControlType=ft.AC_OPTION_GROUP)
    option = types.SimpleNamespace(Name="optAll", ControlType=105, Enabled=True, Parent=group)
    monkeypatch.setattr(ft, "_resolve", lambda app, form, path: (None, option))
    app = types.SimpleNamespace(Screen=types.SimpleNamespace(ActiveControl=types.SimpleNamespace(Name=active)))
    warning = ft._focus_missed(app, "frmOrderList", "optAll")
    assert (warning is None) if expected is None else (expected in warning)


class _UnboundForm:
    """Form without RecordSource: Access refuses CurrentRecord (2427)."""
    Dirty = False
    NewRecord = False
    ActiveControl = types.SimpleNamespace(Name="txtFilter")

    @property
    def CurrentRecord(self):
        raise RuntimeError("You entered an expression that has an invalid reference to the property CurrentRecord.")


def test_state_of_an_unbound_form():
    state = ft._frm_state(_UnboundForm(), "frmDashboard")
    assert state == {"form": "frmDashboard", "dirty": False, "new_record": False, "current_record": None,
                     "active_control": "txtFilter"}

def test_prepare_subform_value_uses_the_path(monkeypatch, session):
    seen = []

    def resolve(app, form, path):
        seen.append(path)
        return None, types.SimpleNamespace()

    monkeypatch.setattr(ft, "_resolve", resolve)
    ft.cmd_prepare("frmOrders", [{"value": {"txtQty": 3}}], subform="sfrItems")
    assert seen == ["sfrItems.txtQty"]


def test_select_all_only_for_text_controls():
    ctl = types.SimpleNamespace(ControlType=ft.AC_TEXT_BOX, Text="Item 03", Name="txtName",
                                SelStart=None, SelLength=None)
    app = types.SimpleNamespace(Screen=types.SimpleNamespace(ActiveControl=ctl))
    assert ft._select_all(app) == "txtName"
    assert (ctl.SelStart, ctl.SelLength) == (0, 7)
    button = types.SimpleNamespace(ControlType=ft.AC_COMMAND_BUTTON, Name="cmdSave")
    assert ft._select_all(types.SimpleNamespace(Screen=types.SimpleNamespace(ActiveControl=button))) is None


# -- phase 4: dialogs and records that were not saved -----------------------------------------

BOX_BUTTONS = [{"hwnd": 11, "id": 6, "name": "yes", "text": "&Ja"},
               {"hwnd": 12, "id": 7, "name": "no", "text": "&Nein"},
               {"hwnd": 13, "id": 2, "name": "cancel", "text": "Abbrechen"}]


@pytest.mark.parametrize("button, hwnd", [("yes", 11), ("No", 12), ("IDYES", 11), (2, 13), ("Ja", 11), ("abbrechen", 13)])
def test_choose_button(button, hwnd):
    assert ft.choose_button(BOX_BUTTONS, button)["hwnd"] == hwnd


def test_ok_matches_the_lone_button_of_a_vbokonly_box():
    """vbOKOnly: the OK button has id 2."""
    assert ft.choose_button([{"hwnd": 20, "id": 2, "name": "cancel", "text": "OK"}], "ok")["hwnd"] == 20


def test_unknown_button_lists_the_offered_ones():
    with pytest.raises(ValueError, match="offers: yes"):
        ft.choose_button(BOX_BUTTONS, "retry")


def test_popup_form_does_not_block():
    popup = {"open": True, "main_enabled": False, "dialogs": [{"hwnd": 1, "class": "OFormPopup"}]}
    box = {"open": True, "main_enabled": False, "dialogs": [{"hwnd": 2, "class": "#32770"}]}
    unknown = {"open": True, "main_enabled": False, "dialogs": []}
    assert not ft._blocking(popup)
    assert ft._blocking(box)
    assert ft._blocking(unknown)


def test_input_only_to_the_open_popup_form(session, posted, monkeypatch):
    session.modal = True
    session.modal_state = lambda: {"open": True, "main_enabled": False,
                                   "dialogs": [{"hwnd": 900, "class": "OFormPopup", "title": "frmPopup"}]}
    monkeypatch.setattr(ft, "_popup_forms", lambda app, hwnds: ["frmPopup"])
    blocked = ft._dialog_guard(session, "frmOrders")
    assert "frmPopup" in blocked["error"]
    assert ft._dialog_guard(session, "frmPopup") is None


def test_unsaved_warning_when_the_record_stays_dirty():
    before = {"frmOrders": (True, 3), "frmOrders.sfrItems": (False, 1), "__active__": ("txtNote", 109)}
    after = {"frmOrders": (True, 3), "frmOrders.sfrItems": (False, 1), "__active__": ("txtNote", 109)}
    warnings = ft.unsaved_warnings(before, after, lambda path, state: True)
    assert len(warnings) == 1 and "frmOrders" in warnings[0] and "record 3" in warnings[0]


def test_no_unsaved_warning_after_saving_or_moving():
    before = {"frmOrders": (True, 3)}
    assert ft.unsaved_warnings(before, {"frmOrders": (False, 3)}, lambda p, s: True) == []
    assert ft.unsaved_warnings(before, {"frmOrders": (True, 4)}, lambda p, s: True) == []


def test_click_leaving():
    leaving = ft._click_leaving("frmOrders", "sfrItems.txtName", None)
    assert leaving("frmOrders", (True, 1))               # main record is left when entering the subform
    assert not leaving("frmOrders.sfrItems", (True, 1))  # same record of the clicked subform
    row = ft._click_leaving("frmItems", "txtName", 4)
    assert row("frmItems", (True, 3))
    assert not row("frmItems", (True, 4))


def test_answer_needs_an_open_message_box(session):
    result = ft.cmd_dialog("answer", button="yes")
    assert "no message box" in result["error"]


def test_answer_needs_a_button(session):
    with pytest.raises(ValueError, match="button"):
        ft.cmd_dialog("answer")


def test_keys_refuse_when_the_form_is_not_active(session, posted, monkeypatch):
    class NoForm:
        @property
        def ActiveForm(self):
            raise RuntimeError("no active form")

    monkeypatch.setattr(session.app, "Screen", NoForm(), raising=False)
    result = ft.cmd_keys([{"chars": "Ann"}, {"key": "tab"}], form="frmOrders")
    assert posted == []
    assert "no form is active" in result["error"] and result["steps_skipped"] == 2


def test_keys_stop_when_another_form_becomes_active(session, posted, monkeypatch):
    names = iter(["frmOrders", "frmOther"])

    class Switching:
        @property
        def ActiveForm(self):
            return type("F", (), {"Name": next(names)})

    monkeypatch.setattr(session.app, "Screen", Switching(), raising=False)
    result = ft.cmd_keys([{"key": "enter"}, {"chars": "x"}], form="frmOrders")
    assert [p[0] for p in posted] == ["key"]
    assert "the active form is frmOther" in result["error"]
    assert result["steps_skipped"] == 1


def test_keys_without_form_are_not_checked(session, posted, monkeypatch):
    monkeypatch.setattr(session.app, "Screen", None, raising=False)
    assert "error" not in ft.cmd_keys([{"chars": "a"}])
    assert posted


# -- value of check boxes and options after a click --------------------------------------------

@pytest.mark.parametrize("before, after, warns", [
    ({"value": 0}, {"value": -1}, False),
    ({"value": 0}, {"value": 0}, True),
    ({"value": 1, "option": 2}, {"value": 2, "option": 2}, False),
    ({"value": 2, "option": 2}, {"value": 2, "option": 2}, False),  # was chosen already
    ({"value": 1, "option": 2}, {"value": 1, "option": 2}, True),
])
def test_toggle_warning(before, after, warns):
    assert bool(ft.toggle_warning("chkPaid", before, after)) is warns

class _RowHits:
    """Continuous form, rows of 100 px from y=0; the check box design place is x 200..239, y 30..69 of its row.
    Every row reports the same rectangle; `real_x` is where the box really is."""
    DESIGN, COVER = (200, 1030, 40, 40), (0, 1030, 150, 40)

    def __init__(self, real_x):
        self.real_x, self.probed = real_x, []

    def control_rect(self, ctl):
        return self.COVER if ctl.Name == "lblCover" else self.DESIGN

    def rect_at(self, x, y):
        self.probed.append((x, y))
        if self.real_x is not None and self.real_x <= x < self.real_x + 40 and 30 <= y % 100 < 70:
            return self.DESIGN
        return self.COVER


def _row_point(monkeypatch, real_x, width=1000, x=220):
    hits = _RowHits(real_x)
    ctl = types.SimpleNamespace(Name="chkDone", ControlType=106, Enabled=True, Visible=True, Section=0,
                                HorizontalAnchor=0, VerticalAnchor=0)
    cover = types.SimpleNamespace(Name="lblCover", Section=0, HorizontalAnchor=2, VerticalAnchor=0)
    controls = lambda i: (ctl, cover)[i]  # noqa: E731
    controls.Count = 2
    frm = types.SimpleNamespace(Width=400 * 15, Controls=controls)  # 400 px at 96 dpi
    monkeypatch.setattr(ft, "FormHitTest", lambda hwnd: hits)
    return hits, lambda: ft._row_point(frm, ctl, 1, (0, 0, width, 500), 96, x, 250, 0.5, 0.5)  # third row


@pytest.mark.parametrize("real_x, expected", [(200, 220), (800, 820), (530, 550)])  # design, all, pushed aside
def test_row_point_finds_the_control_in_its_row(monkeypatch, real_x, expected):
    hits, find = _row_point(monkeypatch, real_x)
    x, y, in_view = find()
    assert abs(x - expected) <= 1 and 230 <= y < 270 and in_view
    assert all(200 <= py < 300 for _, py in hits.probed), "the search left the row"


def test_covered_control_in_a_row_is_an_error(monkeypatch):
    hits, find = _row_point(monkeypatch, None)
    with pytest.raises(ft.geo.ControlNotReachable, match="chkDone cannot be clicked.*lblCover"):
        find()
    assert all(200 <= py < 300 for _, py in hits.probed)


def test_row_point_scrolled_out_or_without_hit_test(monkeypatch):
    assert _row_point(monkeypatch, 200, x=1200)[1]() == (1200, 250, False)
    _, find = _row_point(monkeypatch, 200)

    def no_accessible_object(hwnd):
        raise RuntimeError("no accessible object")

    monkeypatch.setattr(ft, "FormHitTest", no_accessible_object)
    assert find() == (220, 250, True)


# -- sizes beyond 32767 twips --------------------------------------------------------------------

@pytest.mark.parametrize("typed, full, expected", [(6000, None, 6000), (32767, 32767, 32767), (32767, 40000, 40000)])
def test_twips_beyond_the_integer_limit(typed, full, expected):
    def properties(name):
        assert name == "Width" and full is not None, "the typed value is enough below the limit"
        return types.SimpleNamespace(Value=full)

    assert ft._twips(types.SimpleNamespace(Width=typed, Properties=properties), "Width") == expected
