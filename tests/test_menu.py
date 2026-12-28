"""
Tests for context menus (msaccess_ui_pilot.menu, actions.cmd_menu, right click) without Access.

Run with:
    python -m pytest tests/test_menu.py
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from msaccess_ui_pilot import actions as ft  # noqa: E402
from msaccess_ui_pilot import menu as mnu  # noqa: E402
from test_actions import _FakeSession  # noqa: E402

ITEMS = [("Filter", 0, False), ("Locked", mnu.STATE_UNAVAILABLE, False), ("Twice", 0, False), ("Twice", 0, False),
         ("Copy\tCtrl+C", mnu.STATE_CHECKED, False), ("More", mnu.STATE_HAS_POPUP, False), ("Old more", 0, True)]


class _FakeMenu:
    """A menu window that reacts to posted keys: Down marks the next entry, Enter and Escape close it."""

    def __init__(self, items=ITEMS, stuck=False):
        self.items, self.stuck = list(items), stuck
        self.mark, self.is_open, self.keys, self.ran = None, True, [], None
        self.submenu = False
        self.hover = {}  # number of the key -> what the mouse pointer does after it: "submenu" or an index to mark

    def find(self, pid=None):
        return next(self.find_all(pid), None)

    def find_all(self, pid=None):
        if self.submenu:
            yield mnu.OpenMenu(60, "#32768", 61, [("Inner", 0, False)])
        if self.is_open:
            yield self.outer()

    def window_open(self, hwnd):
        return self.submenu if hwnd == 60 else self.is_open

    def outer(self):
        items = [(text, state | (mnu.STATE_FOCUSED if i == self.mark else 0), sub)
                 for i, (text, state, sub) in enumerate(self.items)]
        return mnu.OpenMenu(50, "#32768", 51, items)

    def key(self, hwnd, key):
        self.keys.append(key)
        if hwnd == 61:
            assert key == "escape", "only Escape may go to the submenu"
            self.submenu = False
            return
        assert hwnd == 51
        if key == "down" and not self.stuck:
            self.mark = 0 if self.mark is None else (self.mark + 1) % len(self.items)
        elif key == "enter":
            self.ran, self.is_open = self.items[self.mark][0], False
        elif key == "escape":
            self.is_open = False
        action = self.hover.pop(len(self.keys), None)
        if action == "submenu":
            self.submenu = True
        elif action is not None:
            self.mark = action


@pytest.fixture
def menu(monkeypatch):
    fake = _FakeMenu()
    session = _FakeSession()
    session.open_menu = fake.find
    monkeypatch.setattr(ft, "_session", session)
    monkeypatch.setattr(ft, "SETTLE", 0)
    monkeypatch.setattr(ft, "MENU_WAIT", 0.1)
    monkeypatch.setattr(mnu, "MARK_WAIT", 0)
    monkeypatch.setattr(mnu, "find_menus", fake.find_all)
    monkeypatch.setattr(mnu.w32, "post_key_down", fake.key)
    monkeypatch.setattr(mnu.w32, "is_window", fake.window_open)
    monkeypatch.setattr(mnu.w32, "is_visible", fake.window_open)
    return fake


def test_entries():
    entries = _FakeMenu().find().entries
    assert entries[0] == {"text": "Filter", "enabled": True}
    assert entries[1] == {"text": "Locked", "enabled": False}
    assert entries[4] == {"text": "Copy", "enabled": True, "checked": True}
    assert entries[5]["submenu"] and entries[6]["submenu"]


def test_invisible_entries_are_left_out():
    menu = mnu.OpenMenu(50, mnu.NET_UI_MENU, 51, [("", mnu.STATE_INVISIBLE | mnu.STATE_UNAVAILABLE, False),
                                                  ("Cut", 0, False), ("Copy", mnu.STATE_FOCUSED, False)])
    assert [entry["text"] for entry in menu.entries] == ["Cut", "Copy"]
    assert menu.marked == 1


@pytest.mark.parametrize("states, expected", [
    ([0, 0], None), ([0, 4], 1), ([0x80, 0], 0),
    ([0x80, 4], 1),  # the mouse pointer marks one, the keys another
    ([4, 4], None),
])
def test_marked_index(states, expected):
    assert mnu.marked_index(states) == expected


def test_choose_marks_the_entry_and_presses_enter(menu):
    result = ft.cmd_menu("choose", text="&copy")
    assert menu.keys == ["down"] * 5 + ["enter"]
    assert menu.ran == "Copy\tCtrl+C"
    assert result["chosen"]["text"] == "Copy" and result["menu_closed"] is True
    assert "menu" not in result and "error" not in result


@pytest.mark.parametrize("text, message", [("Nope", "it offers: 'Filter'"), ("Locked", "disabled"),
                                           ("Twice", "2 entries"), ("More", "submenu")])
def test_entries_that_cannot_be_chosen(menu, text, message):
    with pytest.raises(ValueError, match=message):
        ft.cmd_menu("choose", text=text)
    assert menu.keys == [] and menu.is_open


def test_no_enter_if_the_entry_cannot_be_marked(menu):
    menu.stuck = True
    result = ft.cmd_menu("choose", text="Filter")
    assert "could not be marked" in result["error"]
    assert "enter" not in menu.keys and result["menu"]["open"] is True


@pytest.mark.parametrize("hover", [{2: "submenu"}, {1: "submenu", 4: "submenu"}, {3: 6}, {4: 0, 7: "submenu"}])
def test_choose_in_spite_of_the_mouse_pointer(menu, hover):
    menu.hover = dict(hover)
    result = ft.cmd_menu("choose", text="Copy")
    assert "error" not in result, result
    assert menu.ran == "Copy\tCtrl+C" and menu.hover == {}


def test_choose_from_the_parent_of_an_open_submenu(menu):
    menu.submenu = True
    assert ft.cmd_menu("choose", text="Filter")["chosen"]["text"] == "Filter"
    assert menu.keys == ["escape", "down", "enter"]


def test_no_choice_if_the_menu_was_closed_meanwhile(menu, monkeypatch):
    def close(hwnd, key):
        menu.is_open = False

    monkeypatch.setattr(mnu.w32, "post_key_down", close)
    assert "nothing was chosen" in ft.cmd_menu("choose", text="Copy")["error"]


def test_close_and_read(menu):
    assert len(ft.cmd_menu("read")["menu"]["entries"]) == len(ITEMS)
    assert ft.cmd_menu("close")["menu_closed"] is True
    assert menu.keys == ["escape"]
    assert ft.cmd_menu("read")["menu"] == {"open": False}
    assert "error" not in ft.cmd_menu("close")
    assert "no context menu is open" in ft.cmd_menu("choose", text="Filter")["error"]


@pytest.mark.parametrize("kwargs", [{"action": "open"}, {"action": "choose"}, {"action": "close", "text": "Filter"}])
def test_invalid_menu_arguments(menu, kwargs):
    with pytest.raises(ValueError):
        ft.cmd_menu(**kwargs)
    assert menu.keys == []


@pytest.mark.parametrize("call", [
    lambda: ft.cmd_open("frmOrders"),
    lambda: ft.cmd_prepare("frmOrders", [{"goto": 1}]),
    lambda: ft.cmd_click("frmOrders", "txtCustomer"),
    lambda: ft.cmd_click("frmOrders", "txtCustomer", button="right"),
    lambda: ft.cmd_keys([{"chars": "a"}]),
    lambda: ft.cmd_combo("frmOrders", "cboStatus", text="Open"),
])
def test_other_commands_report_the_open_menu(menu, call):
    result = call()
    assert "context menu" in result["error"]
    assert result["menu"]["open"] is True
    assert menu.keys == []


def test_message_box_goes_first(menu):
    ft._session.modal = True
    assert "message box" in ft.cmd_menu("choose", text="Filter")["error"]
    assert menu.keys == []


@pytest.mark.parametrize("opens", [True, False])
def test_right_click_reports_the_menu(menu, monkeypatch, opens):
    menu.is_open = False
    clicks = []

    def right_click(hwnd, x, y):
        clicks.append((hwnd, x, y))
        menu.is_open = opens

    monkeypatch.setattr(ft, "_click_plan", lambda *args: {"clicks": [(1, 5, 6)], "cached": False})
    monkeypatch.setattr(ft.w32, "post_right_click", right_click)
    monkeypatch.setattr(ft.w32, "post_click", lambda *args, **kwargs: pytest.fail("left click sent"))
    monkeypatch.setattr(ft.w32, "class_name", lambda hwnd: "OForm")
    result = ft.cmd_click("frmOrders", "txtCustomer", button="right")
    assert clicks == [(1, 5, 6)]
    assert result["menu"]["open"] is opens
    assert "error" not in result


@pytest.mark.parametrize("kwargs", [{"button": "middle"}, {"button": "right", "double": True}])
def test_invalid_click_button(menu, kwargs):
    with pytest.raises(ValueError):
        ft.cmd_click("frmOrders", "txtCustomer", **kwargs)
