"""
Open context menus: find the menu window, read its entries, mark one.

Access shows a context menu in one of three window classes (found by
experiment, Access 365):

- ``Net UI Tool Window``: ``ShortcutMenuBar`` and the built-in menus, next to
  the clicked control.  Its child ``NetUIHWND`` has the entries and the keys.
- ``MsoCommandBarPopup``: ``CommandBar.ShowPopup``; without coordinates it opens
  at the real mouse cursor.
- ``#32768``: a Windows menu (``TrackPopupMenu``).

All three open and stay open while Access is hidden or behind other windows, and
are then visible on the screen all the same.  The entries are read through
IAccessible.  COM calls are served while such a menu is open.

Entries are chosen with Down and Enter, not with a mouse message: when another
window covers the entry on the screen, a posted click is lost without an error (a
Net UI menu even closes); keys arrive, and the marked entry can be checked before
Enter is sent.  Down also stops at disabled entries.

The user goes on working meanwhile: the real mouse pointer over an open menu marks
another entry or opens a submenu.  mark_entry closes such a submenu and goes on.
"""

import time
from typing import Any, Iterator, Optional

from . import win32 as w32

NET_UI_MENU = "Net UI Tool Window"
MENU_CLASSES = ("#32768", "MsoCommandBarPopup", NET_UI_MENU)

DISPID_ACC_CHILD_COUNT = -5001
DISPID_ACC_CHILD = -5002
DISPID_ACC_NAME = -5003
DISPID_ACC_ROLE = -5006
DISPID_ACC_STATE = -5007
ROLE_MENU_ITEM = 12
STATE_UNAVAILABLE = 0x1
STATE_FOCUSED = 0x4
STATE_CHECKED = 0x10
STATE_HOT_TRACKED = 0x80
STATE_INVISIBLE = 0x8000
STATE_HAS_POPUP = 0x40000000

MAX_DEPTH = 4  # Net UI: window > group > entry
MARK_WAIT = 0.4  # seconds for the menu to mark the next entry after Down
MARK_ROUNDS = 3  # times through the menu, if the mouse pointer marks other entries meanwhile


# -- pure helpers ----------------------------------------------------------------------------

def entry_from(name: Any, state: int, has_children: bool) -> dict:
    """Entry of a menu from its accessible name and state."""
    entry = {"text": str(name or "").split("\t")[0].strip(), "enabled": not state & STATE_UNAVAILABLE}
    if state & STATE_CHECKED:
        entry["checked"] = True
    if state & STATE_HAS_POPUP or has_children:
        entry["submenu"] = True
    return entry


def marked_index(states: list) -> Optional[int]:
    """Index of the marked entry, None if there is none or it is not clear.  The
    mouse pointer can mark a second entry; the one with the focus takes Enter."""
    for flag in (STATE_FOCUSED, STATE_HOT_TRACKED):
        marked = [i for i, state in enumerate(states) if state & flag]
        if marked:
            return marked[0] if len(marked) == 1 else None
    return None


def entries_with(entries: list, text: str) -> list:
    """Indexes of the entries with this text ('&' of the access key and case do not matter)."""
    wanted = {text.strip().casefold(), text.replace("&", "").strip().casefold()}
    return [i for i, entry in enumerate(entries) if entry["text"].casefold() in wanted]


def choose_entry(entries: list, text: str) -> int:
    """Index of the entry with this text ('&' of the access key and case do not
    matter).  ValueError if it is missing, ambiguous, disabled or a submenu."""
    found = entries_with(entries, text)
    offered = ", ".join(repr(entry["text"]) for entry in entries)
    if not found:
        raise ValueError(f"no entry {text!r} in the open menu; it offers: {offered}")
    if len(found) > 1:
        raise ValueError(f"{len(found)} entries of the open menu have the text {text!r}; nothing was chosen")
    entry = entries[found[0]]
    if not entry["enabled"]:
        raise ValueError(f"the menu entry {entry['text']!r} is disabled; nothing was chosen")
    if entry.get("submenu"):
        raise ValueError(f"the menu entry {entry['text']!r} opens a submenu; entries of submenus are not supported")
    return found[0]


# -- reading ---------------------------------------------------------------------------------

def _get(ole: Any, dispid: int, *args) -> Any:
    import pythoncom

    return ole.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, True, *args)


def _collect(ole: Any, items: list, depth: int = 0) -> None:
    """(name, state, has children) of the menu items below an accessible object, in order."""
    import pythoncom

    for index in range(1, int(_get(ole, DISPID_ACC_CHILD_COUNT) or 0) + 1):
        try:
            child = _get(ole, DISPID_ACC_CHILD, index)
        except pythoncom.com_error:  # a simple element without an object of its own
            child = None
        target, child_id = (ole, index) if child is None else (getattr(child, "_oleobj_", child), 0)
        try:
            if _get(target, DISPID_ACC_ROLE, child_id) == ROLE_MENU_ITEM:
                nested = child is not None and bool(_get(target, DISPID_ACC_CHILD_COUNT))
                items.append((_get(target, DISPID_ACC_NAME, child_id),
                              int(_get(target, DISPID_ACC_STATE, child_id) or 0), nested))
            elif child is not None and depth < MAX_DEPTH:
                _collect(target, items, depth + 1)
        except pythoncom.com_error:
            continue


def _read_items(hwnd: int) -> list:
    import pythoncom

    ptr = w32.accessible_pointer(hwnd)
    if not ptr:
        return []
    try:
        root = pythoncom.ObjectFromAddress(ptr, pythoncom.IID_IDispatch)  # adds its own reference
    finally:
        w32.release_pointer(ptr)
    items: list = []
    try:
        _collect(root, items)
    except pythoncom.com_error:  # the menu closed meanwhile
        return []
    return items


class OpenMenu:
    """An open context menu: window, window that takes the keys, entries."""

    def __init__(self, hwnd: int, cls: str, target: int, items: list):
        self.hwnd = hwnd
        self.cls = cls
        self.target = target
        # the built-in menus also contain the entries that do not apply, without text or size
        items = [item for item in items if not item[1] & STATE_INVISIBLE]
        self.entries = [entry_from(*item) for item in items]
        self.marked = marked_index([item[1] for item in items])

    def info(self) -> dict:
        return {"open": True, "class": self.cls, "entries": self.entries}

    @property
    def is_open(self) -> bool:
        return w32.is_window(self.hwnd) and w32.is_visible(self.hwnd)


def find_menus(pid: int) -> Iterator[OpenMenu]:
    """The open context menus of process pid: an open submenu comes before its parent."""
    for window in w32.top_windows(pid):
        cls = window["class"]
        if cls not in MENU_CLASSES:
            continue
        hwnd = window["hwnd"]
        target = w32.find_child(hwnd, "NetUIHWND") if cls == NET_UI_MENU else hwnd
        items = _read_items(target) if target and w32.responds(target) else []
        if not items and cls == NET_UI_MENU:
            continue  # the class is also used for tool tips and toolbars
        yield OpenMenu(hwnd, cls, target, items)


def find_menu(pid: int) -> Optional[OpenMenu]:
    """The open context menu of process pid (the innermost if a submenu is open), or None."""
    return next(find_menus(pid), None)


def menu_with_entry(pid: int, menu: OpenMenu, text: str) -> OpenMenu:
    """The open menu that has an entry with this text; `menu` if there is none.  The
    mouse pointer may have opened a submenu in front of the wanted menu."""
    for candidate in (menu, *find_menus(pid)):
        if entries_with(candidate.entries, text):
            return candidate
    return menu


# -- input -----------------------------------------------------------------------------------

def mark_entry(pid: int, menu: OpenMenu, index: int) -> bool:
    """Press Down until the entry is marked; a submenu that the mouse pointer opened
    is closed first.  False if that did not work."""
    current = find_menu(pid)
    for _ in range(MARK_ROUNDS * (len(menu.entries) + 2)):
        if current is not None and current.hwnd != menu.hwnd and menu.is_open:
            _escape(current)
            current = find_menu(pid)
            continue
        if current is None or current.hwnd != menu.hwnd or current.entries != menu.entries:
            return False  # closed, or its entries changed
        if current.marked == index:
            return True
        before = current.marked
        w32.post_key_down(menu.target, "down")
        end = time.monotonic() + MARK_WAIT
        while True:
            time.sleep(0.03)
            current = find_menu(pid)
            if current is None or current.marked != before or time.monotonic() > end:
                break
    return False


def wait_closed(menu: OpenMenu, timeout: float) -> bool:
    end = time.monotonic() + timeout
    while menu.is_open:
        if time.monotonic() > end:
            return False
        time.sleep(0.03)
    return True


def _escape(menu: OpenMenu) -> None:
    """Close this menu or submenu; no error if it closed by itself meanwhile."""
    try:
        w32.post_key_down(menu.target or menu.hwnd, "escape")
    except OSError:
        if menu.is_open:
            raise
    wait_closed(menu, 1.0)


def close_menu(pid: int, attempts: int = 5) -> bool:
    """Escape until no menu is open (one Escape per open submenu)."""
    for _ in range(attempts):
        menu = find_menu(pid)
        if menu is None:
            return True
        _escape(menu)
    return find_menu(pid) is None
