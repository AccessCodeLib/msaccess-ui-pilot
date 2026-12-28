"""
Tests for msaccess_ui_pilot.win32 without touching real windows.

Pure helpers are tested directly; message sequences and dialog reading are
tested with the low-level functions patched.  A source scan makes sure the
form modules never call global input or foreground APIs.

Run with:
    python -m pytest tests/test_win32.py
"""

import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

from msaccess_ui_pilot import win32 as w32  # noqa: E402


def test_resolve_key():
    assert w32.resolve_key("enter") == 0x0D
    assert w32.resolve_key("F4") == 0x73
    assert w32.resolve_key(0x41) == 0x41
    with pytest.raises(ValueError, match="unknown key"):
        w32.resolve_key("hyper")


def test_key_lparam_bits():
    assert w32.make_key_lparam(0x1C, up=False) == 0x001C0001
    assert w32.make_key_lparam(0x1C, up=True) == 0xC01C0001


def test_pack_point():
    assert w32.pack_point(133, 187) == (187 << 16) | 133
    assert w32.pack_point(-1, 0) == 0xFFFF


def test_utf16_units_split_surrogates():
    assert w32.utf16_units("aé\U0001F600") == [0x61, 0xE9, 0xD83D, 0xDE00]


def test_button_names():
    assert w32.button_name(2) == "IDCANCEL"  # also the OK button of a vbOKOnly MsgBox
    assert w32.button_name(6) == "IDYES"
    assert w32.button_name(42) == "42"


@pytest.fixture
def posted(monkeypatch):
    sent = []
    monkeypatch.setattr(w32, "post", lambda hwnd, msg, wp, lp: sent.append((hwnd, msg, wp, lp)))
    monkeypatch.setattr(w32.time, "sleep", lambda s: None)
    return sent


def test_post_chars_one_wm_char_per_unit(posted):
    w32.post_chars(7, "a b")
    assert posted == [(7, w32.WM_CHAR, ord("a"), 1), (7, w32.WM_CHAR, ord(" "), 1), (7, w32.WM_CHAR, ord("b"), 1)]


def test_post_key_down_then_up(posted, monkeypatch):
    monkeypatch.setattr(w32, "key_lparam", lambda vk, up: ("up" if up else "down", vk))
    w32.post_key(7, "tab")
    assert posted == [(7, w32.WM_KEYDOWN, 0x09, ("down", 0x09)), (7, w32.WM_KEYUP, 0x09, ("up", 0x09))]


def test_post_key_space_is_one_char(posted):
    w32.post_key(7, "space")  # key-down/up would press a button twice
    assert posted == [(7, w32.WM_CHAR, ord(" "), 1)]


def test_post_click_sequence(posted):
    w32.post_click(9, 10, 20)
    lp = w32.pack_point(10, 20)
    assert [m[1:] for m in posted] == [(w32.WM_MOUSEMOVE, 0, lp), (w32.WM_LBUTTONDOWN, w32.MK_LBUTTON, lp),
                                       (w32.WM_LBUTTONUP, 0, lp)]


def test_post_double_click_adds_dblclk(posted):
    w32.post_click(9, 10, 20, double=True)
    assert [m[1] for m in posted] == [w32.WM_MOUSEMOVE, w32.WM_LBUTTONDOWN, w32.WM_LBUTTONUP,
                                      w32.WM_LBUTTONDBLCLK, w32.WM_LBUTTONUP]


def test_right_click_without_button_up(posted):
    w32.post_right_click(9, 10, 20)  # Access fires MouseUp on the button-down already
    lp = w32.pack_point(10, 20)
    assert [m[1:] for m in posted] == [(w32.WM_MOUSEMOVE, 0, lp), (w32.WM_RBUTTONDOWN, w32.MK_RBUTTON, lp)]


def test_dialog_answers(posted):
    w32.click_dialog_button(31)
    w32.post_dialog_command(30, 7)
    assert posted == [(31, w32.BM_CLICK, 0, 0), (30, w32.WM_COMMAND, 7, 0)]


def test_dialog_info(monkeypatch):
    children = [
        {"hwnd": 1, "class": "Static", "text": "Save the changes?", "parent": 100, "visible": True},
        {"hwnd": 2, "class": "Static", "text": "", "parent": 100, "visible": True},  # icon
        {"hwnd": 3, "class": "Button", "text": "&Yes", "parent": 100, "visible": True},
        {"hwnd": 4, "class": "Button", "text": "&No", "parent": 100, "visible": True},
        {"hwnd": 5, "class": "Button", "text": "Hidden", "parent": 100, "visible": False},
        {"hwnd": 6, "class": "Edit", "text": "", "parent": 100, "visible": True},
    ]
    ids = {3: 6, 4: 7, 5: 2}
    monkeypatch.setattr(w32, "child_windows", lambda hwnd: children)
    monkeypatch.setattr(w32, "class_name", lambda hwnd: "#32770")
    monkeypatch.setattr(w32, "window_text", lambda hwnd: "frmOrders")
    monkeypatch.setattr(w32, "text_timeout", lambda hwnd: "typed")
    monkeypatch.setattr(w32._user32, "GetDlgCtrlID", lambda hwnd: ids[hwnd])
    monkeypatch.setattr(w32._user32, "IsWindowEnabled", lambda hwnd: True)

    info = w32.dialog_info(100)

    assert info["title"] == "frmOrders"
    assert info["texts"] == ["Save the changes?"]
    assert [(b["text"], b["id"], b["name"]) for b in info["buttons"]] == [("&Yes", 6, "IDYES"), ("&No", 7, "IDNO")]
    assert info["edits"] == [{"hwnd": 6, "text": "typed"}]


def test_modal_windows_filters_classes(monkeypatch):
    monkeypatch.setattr(w32, "top_windows", lambda pid: [
        {"hwnd": 1, "class": "OMain"}, {"hwnd": 2, "class": "#32770"}, {"hwnd": 3, "class": "OFormPopup"}])
    assert [w["hwnd"] for w in w32.modal_windows(4711)] == [2, 3]


FORBIDDEN_CALLS = ("keybd_event", "SendInput", "mouse_event", "SetCursorPos", "SetForegroundWindow",
                   "BringWindowToTop", "AttachThreadInput", "AppActivate", "SendKeys", "SetActiveWindow")


PACKAGE = ROOT / "src" / "msaccess_ui_pilot"


def _without_function(source: str, name: str) -> str:
    """Source with the body of top-level function `name` cut out."""
    match = re.search(rf"^def {name}\(.*?(?=^\S)", source, re.MULTILINE | re.DOTALL)
    assert match, f"function {name} not found"
    return source[:match.start()] + source[match.end():]


@pytest.mark.parametrize("module", ["win32.py", "session.py", "geometry.py", "actions.py", "cli.py",
                                    "mcp_server.py", "menu.py"])
def test_no_global_input_or_foreground_calls(module):
    """Never desktop-wide input; the foreground only in activate_window (window state 'front'),
    the real cursor only in move_cursor (show_cursor)."""
    source = (PACKAGE / module).read_text(encoding="utf-8")
    if module == "win32.py":
        source = _without_function(_without_function(source, "activate_window"), "move_cursor")
    for name in FORBIDDEN_CALLS:
        assert not re.search(rf"\b{name}\s*\(", source), f"{module} calls {name}"


def test_move_cursor_only_with_show_cursor():
    source = (PACKAGE / "actions.py").read_text(encoding="utf-8")
    assert source.count("w32.move_cursor(") == 1
    body = re.search(r"^def _cursor_to\(.*?(?=^\S)", source, re.MULTILINE | re.DOTALL).group(0)
    assert 'if not getattr(session, "show_cursor", False):\n        return' in body
    assert "move_cursor" in body


def test_cursor_path_is_smooth_and_ends_at_target():
    path = w32.cursor_path((0, 0), (300, 400), seconds=1.0, fps=60)
    assert path[-1] == (300, 400)
    assert len(path) == 60  # 1 s at 60 fps
    steps = [abs(b[0] - a[0]) + abs(b[1] - a[1]) for a, b in zip(path, path[1:])]
    assert steps[0] < max(steps) and steps[-1] < max(steps)  # eases in and out
    assert w32.cursor_path((5, 5), (5, 5), seconds=0.5)[-1] == (5, 5)
    assert w32.cursor_path((0, 0), (9, 9), seconds=0) == [(9, 9)]  # 0 jumps
    with pytest.raises(ValueError):
        w32.cursor_path((0, 0), (1, 1), seconds=-1)


def test_activate_window_only_on_request():
    """Only bring_to_front activates Access; it is called for window state 'front' and the action 'front'."""
    session_src = (PACKAGE / "session.py").read_text(encoding="utf-8")
    assert session_src.count("activate_window(") == 1
    body = re.search(r"^    def bring_to_front\(.*?(?=^    \S)", session_src, re.MULTILINE | re.DOTALL).group(0)
    assert "w32.activate_window(self.main_hwnd)" in body
    calls = [m.start() for m in re.finditer(r"self\.bring_to_front\(\)", session_src)]
    assert len(calls) == 1
    line_before = session_src[session_src.rfind("\n", 0, session_src.rfind("\n", 0, calls[0]) - 1):calls[0]]
    assert 'if self.window_state == "front":' in line_before
    actions_src = (PACKAGE / "actions.py").read_text(encoding="utf-8")
    assert actions_src.count("bring_to_front()") == 1
    assert 'if action == "front":' in actions_src[actions_src.index("bring_to_front()") - 120:]


def test_no_visible_true_in_session():
    source = (PACKAGE / "session.py").read_text(encoding="utf-8")
    assert not re.search(r"^\s*[\w.]+\.Visible\s*=", source, re.MULTILINE)
