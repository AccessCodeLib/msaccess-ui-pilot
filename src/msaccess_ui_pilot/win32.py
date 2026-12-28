"""
Win32 helpers for focus-free form automation (``msaccess_ui_pilot_*`` tools).

Only window-targeted APIs are used: PostMessage, SendMessageTimeout,
GetGUIThreadInfo, EnumWindows and window queries.  Deliberately NOT used:
SendKeys, keybd_event, SendInput, mouse_event, SetCursorPos, AppActivate --
they act on the whole desktop and would lock the user's PC while a test runs.
SetForegroundWindow, together with AttachThreadInput and BringWindowToTop, is
used in exactly one place, ``activate_window``, when the caller asks for Access in the
foreground (window state 'front', session action 'front'); SetCursorPos only in
``move_cursor``, for the session option show_cursor (screen recordings).

No COM in this module.  Pure helpers (key tables, lParam packing, button ids)
are separate functions so they can be tested without a window.

DPI: importing this module makes the process per-monitor DPI aware
(``ensure_dpi_awareness``), so window rectangles are physical pixels -- the
same unit Access expects in mouse message lParams.
"""

import ctypes
import math
import time
from ctypes import wintypes
from typing import Optional

# Own DLL handles: argtypes set here must not leak into ctypes.windll.user32,
# which the rest of the package uses with its own (implicit) signatures.
_user32 = ctypes.WinDLL("user32", use_last_error=True)
_user32_ptr = ctypes.WinDLL("user32", use_last_error=True)  # SendMessageTimeoutW with a pointer lParam
_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

# -- messages and constants ----------------------------------------------------------------

WM_NULL = 0x0000
WM_SETTEXT = 0x000C
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
WM_ACTIVATEAPP = 0x001C
WM_KEYDOWN = 0x0100
WM_KEYUP = 0x0101
WM_CHAR = 0x0102
WM_COMMAND = 0x0111
WM_HSCROLL = 0x0114
WM_VSCROLL = 0x0115
WM_MOUSEMOVE = 0x0200
WM_LBUTTONDOWN = 0x0201
WM_LBUTTONUP = 0x0202
WM_LBUTTONDBLCLK = 0x0203
WM_RBUTTONDOWN = 0x0204
BM_CLICK = 0x00F5
SB_PAGE_BACK, SB_PAGE_FORWARD = 2, 3  # SB_PAGELEFT/SB_PAGEUP, SB_PAGERIGHT/SB_PAGEDOWN
MK_LBUTTON = 0x0001
MK_RBUTTON = 0x0002
SMTO_ABORTIFHUNG = 0x0002
GW_OWNER = 4
GWL_EXSTYLE = -20
WS_EX_TOPMOST = 0x00000008
SW_SHOWNOACTIVATE = 4

# Dialog command ids.  Note: the OK button of a vbOKOnly MsgBox has id 2 (IDCANCEL).
DIALOG_IDS = {1: "IDOK", 2: "IDCANCEL", 3: "IDABORT", 4: "IDRETRY", 5: "IDIGNORE", 6: "IDYES", 7: "IDNO"}

VK = {
    "backspace": 0x08, "tab": 0x09, "enter": 0x0D, "escape": 0x1B, "space": 0x20,
    "pageup": 0x21, "pagedown": 0x22, "end": 0x23, "home": 0x24,
    "left": 0x25, "up": 0x26, "right": 0x27, "down": 0x28, "delete": 0x2E,
    "f1": 0x70, "f2": 0x71, "f3": 0x72, "f4": 0x73, "f5": 0x74, "f6": 0x75,
    "f7": 0x76, "f8": 0x77, "f9": 0x78, "f10": 0x79, "f11": 0x7A, "f12": 0x7B,
}

# Classes of the modal windows Access shows: VBA MsgBox/InputBox and popup forms (acDialog).
MODAL_CLASSES = ("#32770", "OFormPopup")


class GUITHREADINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("flags", wintypes.DWORD),
        ("hwndActive", wintypes.HWND),
        ("hwndFocus", wintypes.HWND),
        ("hwndCapture", wintypes.HWND),
        ("hwndMenuOwner", wintypes.HWND),
        ("hwndMoveSize", wintypes.HWND),
        ("hwndCaret", wintypes.HWND),
        ("rcCaret", wintypes.RECT),
    ]


GA_ROOT = 2

WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

_user32.GetForegroundWindow.restype = wintypes.HWND
_user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
_user32.GetWindowThreadProcessId.restype = wintypes.DWORD
_user32.GetGUIThreadInfo.argtypes = [wintypes.DWORD, ctypes.POINTER(GUITHREADINFO)]
_user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
_user32.SendMessageTimeoutW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
                                        wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t)]
_user32.SendMessageTimeoutW.restype = wintypes.LPARAM
_user32_ptr.SendMessageTimeoutW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, ctypes.c_void_p,
                                            wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t)]
_user32_ptr.SendMessageTimeoutW.restype = wintypes.LPARAM
_user32.MapVirtualKeyW.argtypes = [wintypes.UINT, wintypes.UINT]
_user32.GetParent.argtypes = [wintypes.HWND]
_user32.GetParent.restype = wintypes.HWND
_user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
_user32.GetAncestor.restype = wintypes.HWND
_user32.GetWindow.argtypes = [wintypes.HWND, wintypes.UINT]
_user32.GetWindow.restype = wintypes.HWND
_user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
_user32.IsWindow.argtypes = [wintypes.HWND]
_user32.IsWindowVisible.argtypes = [wintypes.HWND]
_user32.IsWindowEnabled.argtypes = [wintypes.HWND]
_user32.IsIconic.argtypes = [wintypes.HWND]
_user32.IsHungAppWindow.argtypes = [wintypes.HWND]
_user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
_user32.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
_user32.ScreenToClient.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
_user32.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
_user32.GetDpiForWindow.argtypes = [wintypes.HWND]
_user32.GetDlgCtrlID.argtypes = [wintypes.HWND]
_user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
_user32.GetWindowLongW.restype = ctypes.c_long
_user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
_user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
_user32.EnumWindows.argtypes = [WNDENUMPROC, wintypes.LPARAM]
_user32.EnumChildWindows.argtypes = [wintypes.HWND, WNDENUMPROC, wintypes.LPARAM]
_kernel32.OpenProcess.restype = wintypes.HANDLE
_kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
_kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                                 ctypes.POINTER(wintypes.DWORD)]
_kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
_kernel32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
_kernel32.WaitForSingleObject.restype = wintypes.DWORD

_user32.SetForegroundWindow.argtypes = [wintypes.HWND]
_user32.BringWindowToTop.argtypes = [wintypes.HWND]
_user32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]
_kernel32.GetCurrentThreadId.restype = wintypes.DWORD
SW_RESTORE = 9
SM_CXSCREEN = 0
_user32.SetCursorPos.argtypes = [ctypes.c_int, ctypes.c_int]
_user32.GetCursorPos.argtypes = [ctypes.POINTER(wintypes.POINT)]

_ole32 = ctypes.WinDLL("ole32")
_ole32.IIDFromString.argtypes = [wintypes.LPCWSTR, ctypes.c_void_p]
_oleacc = ctypes.WinDLL("oleacc")
_oleacc.AccessibleObjectFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p,
                                               ctypes.POINTER(ctypes.c_void_p)]
_oleacc.AccessibleObjectFromWindow.restype = ctypes.c_long  # HRESULT, checked by the caller

OBJID_NATIVEOM = 0xFFFFFFF0
OBJID_CLIENT = 0xFFFFFFFC
IID_IDISPATCH = "{00020400-0000-0000-C000-000000000046}"
SW_SHOWNORMAL = 1

SYNCHRONIZE = 0x00100000
WAIT_OBJECT_0 = 0
WAIT_TIMEOUT = 0x102
ERROR_INVALID_PARAMETER = 87  # OpenProcess on a PID that no longer exists


def ensure_dpi_awareness() -> None:
    """Make the process per-monitor DPI aware, so window rectangles are physical
    pixels -- the unit Access expects in mouse message lParams.  Must run before
    the first window query; an already set awareness is left as it is."""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PROCESS_PER_MONITOR_DPI_AWARE
    except Exception:  # noqa: BLE001 - already set (E_ACCESSDENIED) or no shcore
        pass


ensure_dpi_awareness()


# -- pure helpers (no window needed) --------------------------------------------------------

def resolve_key(key) -> int:
    """Virtual-key code for a key name ('enter', 'f4', ...) or an int vk."""
    if isinstance(key, int):
        return key
    try:
        return VK[key.lower()]
    except KeyError:
        raise ValueError(f"unknown key '{key}' (known: {', '.join(sorted(VK))})") from None


def make_key_lparam(scan_code: int, up: bool) -> int:
    """lParam of WM_KEYDOWN/WM_KEYUP: repeat count 1, scan code, and for key-up
    the previous-state and transition bits."""
    lparam = 1 | ((scan_code & 0xFF) << 16)
    if up:
        lparam |= (1 << 30) | (1 << 31)
    return lparam


def pack_point(x: int, y: int) -> int:
    """lParam of a mouse message: client coordinates as two signed 16-bit values."""
    return ((y & 0xFFFF) << 16) | (x & 0xFFFF)


def utf16_units(text: str) -> list[int]:
    """UTF-16 code units of text: WM_CHAR carries one unit, so characters
    outside the BMP become two messages (surrogate pair)."""
    data = text.encode("utf-16-le")
    return [int.from_bytes(data[i:i + 2], "little") for i in range(0, len(data), 2)]


def button_name(control_id: int) -> str:
    return DIALOG_IDS.get(control_id, str(control_id))


# -- window queries -------------------------------------------------------------------------

def window_text(hwnd: int) -> str:
    if not hwnd:
        return ""
    buf = ctypes.create_unicode_buffer(512)
    _user32.GetWindowTextW(hwnd, buf, 512)
    return buf.value


def class_name(hwnd: int) -> str:
    if not hwnd:
        return ""
    buf = ctypes.create_unicode_buffer(256)
    _user32.GetClassNameW(hwnd, buf, 256)
    return buf.value


def window_thread_pid(hwnd: int) -> tuple[int, int]:
    """(thread id, process id) of the window."""
    pid = wintypes.DWORD()
    tid = _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    return tid, pid.value


def process_name(pid: int) -> str:
    handle = _kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return "?"
    try:
        buf = ctypes.create_unicode_buffer(1024)
        size = wintypes.DWORD(1024)
        if _kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return buf.value.rsplit("\\", 1)[-1]
        return "?"
    finally:
        _kernel32.CloseHandle(handle)


def open_process_for_wait(pid: int) -> int:
    """Handle to wait for the end of process pid; 0 if the process is gone.
    Raises for other errors (e.g. access denied)."""
    handle = _kernel32.OpenProcess(SYNCHRONIZE, False, pid)
    if handle:
        return handle
    error = ctypes.get_last_error()
    if error == ERROR_INVALID_PARAMETER:
        return 0
    raise ctypes.WinError(error)


def wait_handle(handle: int, timeout_ms: int) -> bool:
    """True if the process handle is signalled (the process has ended)."""
    result = _kernel32.WaitForSingleObject(handle, timeout_ms)
    if result == WAIT_OBJECT_0:
        return True
    if result == WAIT_TIMEOUT:
        return False
    raise ctypes.WinError(ctypes.get_last_error())


def close_handle(handle: int) -> None:
    _kernel32.CloseHandle(handle)


class _RM_UNIQUE_PROCESS(ctypes.Structure):
    _fields_ = [("dwProcessId", wintypes.DWORD), ("ProcessStartTime", wintypes.FILETIME)]


class _RM_PROCESS_INFO(ctypes.Structure):
    _fields_ = [("Process", _RM_UNIQUE_PROCESS),
                ("strAppName", wintypes.WCHAR * 256),
                ("strServiceShortName", wintypes.WCHAR * 64),
                ("ApplicationType", ctypes.c_int),
                ("AppStatus", wintypes.ULONG),
                ("TSSessionId", wintypes.DWORD),
                ("bRestartable", wintypes.BOOL)]


ERROR_MORE_DATA = 234


def pids_using_file(path: str) -> set[int]:
    """PIDs of the processes that have the file open (Windows Restart Manager).

    No COM and no window messages: other processes, the user's Access
    included, are only looked at, never called."""
    rstrtmgr = ctypes.WinDLL("rstrtmgr")
    session = wintypes.DWORD()
    key = ctypes.create_unicode_buffer(64)  # CCH_RM_SESSION_KEY + 1
    error = rstrtmgr.RmStartSession(ctypes.byref(session), 0, key)
    if error:
        raise ctypes.WinError(error)
    try:
        files = (wintypes.LPCWSTR * 1)(path)
        error = rstrtmgr.RmRegisterResources(session, 1, files, 0, None, 0, None)
        if error:
            raise ctypes.WinError(error)
        count = 16
        while True:
            needed, reason = wintypes.UINT(), wintypes.DWORD()
            got = wintypes.UINT(count)
            infos = (_RM_PROCESS_INFO * count)()
            error = rstrtmgr.RmGetList(session, ctypes.byref(needed), ctypes.byref(got), infos,
                                       ctypes.byref(reason))
            if error == ERROR_MORE_DATA:
                count = needed.value + 4
                continue
            if error:
                raise ctypes.WinError(error)
            return {infos[i].Process.dwProcessId for i in range(got.value)}
    finally:
        rstrtmgr.RmEndSession(session)


def foreground_info(own_pid: Optional[int] = None) -> dict:
    """hwnd, pid and process name of the foreground window, and whether it
    belongs to own_pid.  The title is recorded only for the own process: titles
    of the user's windows may contain private data."""
    hwnd = _user32.GetForegroundWindow() or 0
    pid = window_thread_pid(hwnd)[1] if hwnd else 0
    info = {"hwnd": hwnd, "pid": pid, "process": process_name(pid) if pid else "",
            "is_own": bool(own_pid) and pid == own_pid}
    if info["is_own"]:
        info["title"] = window_text(hwnd)
    return info


def focus_window(thread_id: int) -> int:
    """Focus window of a GUI thread (0 if none, e.g. when Access is minimized).

    Read it again before every key: Access shares one edit window (OKttbx)
    between controls and parks it when the focus moves on; a key sent to a
    stale OKttbx handle can crash Access."""
    info = GUITHREADINFO()
    info.cbSize = ctypes.sizeof(GUITHREADINFO)
    if not _user32.GetGUIThreadInfo(thread_id, ctypes.byref(info)):
        raise ctypes.WinError(ctypes.get_last_error())
    return info.hwndFocus or 0


def parent(hwnd: int) -> int:
    return _user32.GetParent(hwnd) or 0


def child_windows(parent_hwnd: int) -> list[dict]:
    """All descendant windows: hwnd, class, text, parent, visible."""
    result: list[dict] = []

    def callback(hwnd, _):
        result.append({
            "hwnd": hwnd,
            "class": class_name(hwnd),
            "text": window_text(hwnd),
            "parent": _user32.GetParent(hwnd) or 0,
            "visible": bool(_user32.IsWindowVisible(hwnd)),
        })
        return True

    _user32.EnumChildWindows(parent_hwnd, WNDENUMPROC(callback), 0)
    return result


def direct_children(hwnd: int, cls: str) -> list[int]:
    return [c["hwnd"] for c in child_windows(hwnd) if c["parent"] == hwnd and c["class"] == cls]


def find_child(parent_hwnd: int, class_prefix: str, text: Optional[str] = None) -> int:
    for child in child_windows(parent_hwnd):
        if child["class"].startswith(class_prefix) and (text is None or child["text"] == text):
            return child["hwnd"]
    return 0


def window_rect(hwnd: int) -> tuple[int, int, int, int]:
    """(left, top, right, bottom) in screen pixels."""
    r = wintypes.RECT()
    _user32.GetWindowRect(hwnd, ctypes.byref(r))
    return r.left, r.top, r.right, r.bottom


def client_size(hwnd: int) -> tuple[int, int]:
    """(width, height) of the client area."""
    r = wintypes.RECT()
    _user32.GetClientRect(hwnd, ctypes.byref(r))
    return r.right - r.left, r.bottom - r.top


def rect_in(hwnd: int, ref: int) -> tuple[int, int, int, int]:
    """(x, y, width, height) of window hwnd in client coordinates of window ref."""
    left, top, right, bottom = window_rect(hwnd)
    pt = wintypes.POINT(left, top)
    _user32.ScreenToClient(ref, ctypes.byref(pt))
    return pt.x, pt.y, right - left, bottom - top


def map_client_point(src: int, dst: int, x: int, y: int) -> tuple[int, int]:
    """Client point of window src in client coordinates of window dst."""
    pt = wintypes.POINT(x, y)
    _user32.ClientToScreen(src, ctypes.byref(pt))
    _user32.ScreenToClient(dst, ctypes.byref(pt))
    return pt.x, pt.y


def dpi_for_window(hwnd: int) -> int:
    try:
        return _user32.GetDpiForWindow(hwnd) or 96
    except Exception:
        return 96


def is_window(hwnd: int) -> bool:
    return bool(_user32.IsWindow(hwnd))


def is_visible(hwnd: int) -> bool:
    return bool(_user32.IsWindowVisible(hwnd))


def is_enabled(hwnd: int) -> bool:
    """False for the Access main window while a modal dialog of Access is open."""
    return bool(_user32.IsWindowEnabled(hwnd))


def is_iconic(hwnd: int) -> bool:
    return bool(_user32.IsIconic(hwnd))


def is_hung(hwnd: int) -> bool:
    return bool(_user32.IsHungAppWindow(hwnd))


def responds(hwnd: int, timeout_ms: int = 1000) -> bool:
    """True if the window's thread processes a sent WM_NULL within the timeout."""
    res = ctypes.c_size_t()
    return bool(_user32.SendMessageTimeoutW(hwnd, WM_NULL, 0, 0, SMTO_ABORTIFHUNG, timeout_ms, ctypes.byref(res)))


def show_no_activate(hwnd: int) -> None:
    """Show a window without activating it (Access 'behind' other windows)."""
    _user32.ShowWindow(hwnd, SW_SHOWNOACTIVATE)


def activate_window(hwnd: int) -> bool:
    """Show a window and bring it to the front.  Only when the caller asks for
    Access in the foreground (window state 'front', session action 'front').

    A hidden window is shown, a minimized one restored; a visible window keeps
    its size and position.  Windows refuses SetForegroundWindow to a process
    in the background (foreground lock); then this thread attaches briefly to
    the input of the current foreground window's thread, which lifts the lock
    for the call, and detaches again.  True if the window is in the foreground."""
    if is_iconic(hwnd):
        _user32.ShowWindow(hwnd, SW_RESTORE)
    elif not is_visible(hwnd):
        _user32.ShowWindow(hwnd, SW_SHOWNORMAL)
    _user32.SetForegroundWindow(hwnd)
    if (_user32.GetForegroundWindow() or 0) == hwnd:
        return True
    foreground = _user32.GetForegroundWindow() or 0
    own_thread = _kernel32.GetCurrentThreadId()
    foreground_thread = window_thread_pid(foreground)[0] if foreground else 0
    attached = bool(foreground_thread) and foreground_thread != own_thread and \
        bool(_user32.AttachThreadInput(own_thread, foreground_thread, True))
    try:
        _user32.BringWindowToTop(hwnd)
        _user32.SetForegroundWindow(hwnd)
    finally:
        if attached:
            _user32.AttachThreadInput(own_thread, foreground_thread, False)
    time.sleep(0.1)
    return (_user32.GetForegroundWindow() or 0) == hwnd


def client_to_screen(hwnd: int, x: int, y: int) -> tuple[int, int]:
    pt = wintypes.POINT(x, y)
    _user32.ClientToScreen(hwnd, ctypes.byref(pt))
    return pt.x, pt.y


def window_center(hwnd: int) -> tuple[int, int]:
    """Center of a window in screen coordinates."""
    left, top, right, bottom = window_rect(hwnd)
    return (left + right) // 2, (top + bottom) // 2


def cursor_path(start: tuple[int, int], end: tuple[int, int], seconds: float,
                fps: int = 60) -> list[tuple[int, int]]:
    """Points of a smooth cursor movement (ease in/out) that takes `seconds`
    (the same on every screen and scaling); 0 jumps to the end."""
    if seconds < 0:
        raise ValueError("cursor seconds must not be negative")
    (x0, y0), (x1, y1) = start, end
    steps = max(1, round(seconds * fps))
    points = []
    for i in range(1, steps + 1):
        t = i / steps
        eased = t * t * (3 - 2 * t)  # smoothstep
        points.append((round(x0 + (x1 - x0) * eased), round(y0 + (y1 - y0) * eased)))
    return points


def cursor_duration(distance: float, seconds: float, screen_width: int) -> float:
    """Duration of a cursor movement like a hand's: `seconds` for half the
    screen width; shorter ways take a little less, longer ways a little more
    (it grows with the logarithm of the distance, Fitts's law).  Relative to
    the screen, so it looks the same on every screen and scaling.
    E.g. seconds=0.6: a tenth of the screen width ~0.33 s, the whole width ~0.76 s."""
    if seconds <= 0 or distance <= 0:
        return 0.0
    reference = max(1.0, screen_width / 2)
    unit = reference / 10  # the size of a target the hand aims at
    return seconds * math.log2(1 + distance / unit) / math.log2(1 + reference / unit)


def screen_width() -> int:
    """Width of the primary screen in pixels."""
    return _user32.GetSystemMetrics(SM_CXSCREEN) or 1920


def move_cursor(x: int, y: int, seconds: float, fps: int = 60) -> None:
    """Move the real mouse cursor visibly to screen point (x, y); `seconds`
    is the duration for half the screen width (see cursor_duration).  Only for
    screen recordings (session option show_cursor): it is the one place that
    touches the global cursor.  Clicks are still sent as window messages."""
    current = wintypes.POINT()
    _user32.GetCursorPos(ctypes.byref(current))
    distance = math.hypot(x - current.x, y - current.y)
    duration = cursor_duration(distance, seconds, screen_width())
    for px, py in cursor_path((current.x, current.y), (x, y), duration, fps):
        _user32.SetCursorPos(px, py)
        time.sleep(1 / fps)


def main_window(pid: int) -> int:
    """The Access main window (class OMain) of process pid, visible or not; 0 if none."""
    for window in top_windows(pid, visible_only=False):
        if window["class"] == "OMain":
            return window["hwnd"]
    return 0


def native_om_pointer(hwnd: int) -> int:
    """Raw IDispatch pointer of the object model behind a window
    (AccessibleObjectFromWindow with OBJID_NATIVEOM): for the Access main
    window (OMain) the Application object of that instance.  0 if none.

    The caller owns one reference and must release it (release_pointer)."""
    return _object_pointer(hwnd, OBJID_NATIVEOM)


def accessible_pointer(hwnd: int) -> int:
    """Raw IDispatch pointer of the IAccessible object of a window's client
    area.  0 if none.  Release it like native_om_pointer."""
    return _object_pointer(hwnd, OBJID_CLIENT)


def _object_pointer(hwnd: int, object_id: int) -> int:
    iid = (ctypes.c_byte * 16)()
    _ole32.IIDFromString(IID_IDISPATCH, ctypes.byref(iid))
    ptr = ctypes.c_void_p()
    result = _oleacc.AccessibleObjectFromWindow(hwnd, object_id, ctypes.byref(iid), ctypes.byref(ptr))
    if result != 0:
        return 0
    return ptr.value or 0


def release_pointer(ptr: int) -> None:
    """IUnknown::Release on a raw interface pointer."""
    if not ptr:
        return
    vtable = ctypes.cast(ctypes.c_void_p(ptr), ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
    release = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(vtable[2])
    release(ptr)


def top_windows(pid: int, visible_only: bool = True) -> list[dict]:
    """Top-level windows of process pid: hwnd, class, title, visible, enabled, owner, rect, topmost."""
    result: list[dict] = []

    def callback(hwnd, _):
        if window_thread_pid(hwnd)[1] == pid and (not visible_only or _user32.IsWindowVisible(hwnd)):
            result.append({
                "hwnd": hwnd,
                "class": class_name(hwnd),
                "title": window_text(hwnd),
                "visible": bool(_user32.IsWindowVisible(hwnd)),
                "enabled": bool(_user32.IsWindowEnabled(hwnd)),
                "owner": _user32.GetWindow(hwnd, GW_OWNER) or 0,
                "rect": window_rect(hwnd),
                "topmost": bool(_user32.GetWindowLongW(hwnd, GWL_EXSTYLE) & WS_EX_TOPMOST),
            })
        return True

    _user32.EnumWindows(WNDENUMPROC(callback), 0)
    return result


def modal_windows(pid: int) -> list[dict]:
    """Visible modal windows (MsgBox/InputBox, acDialog popup forms) of process pid."""
    return [w for w in top_windows(pid) if w["class"] in MODAL_CLASSES]


# -- input as window messages -----------------------------------------------------------------

def post(hwnd: int, msg: int, wparam: int, lparam: int) -> None:
    if not _user32.PostMessageW(hwnd, msg, wparam, lparam):
        raise ctypes.WinError(ctypes.get_last_error())


def send_timeout(hwnd: int, msg: int, wparam: int, lparam: int, timeout_ms: int = 3000) -> int:
    """SendMessageTimeout with SMTO_ABORTIFHUNG; raises on timeout or a hung target."""
    res = ctypes.c_size_t()
    if not _user32.SendMessageTimeoutW(hwnd, msg, wparam, lparam, SMTO_ABORTIFHUNG, timeout_ms,
                                       ctypes.byref(res)):
        raise ctypes.WinError(ctypes.get_last_error())
    return res.value


def key_lparam(vk: int, up: bool) -> int:
    return make_key_lparam(_user32.MapVirtualKeyW(vk, 0), up)


def post_chars(hwnd: int, text: str, delay: float = 0.01) -> None:
    """Text as WM_CHAR messages.  A space is a single WM_CHAR ' ' -- a posted
    Space key-down/up would click a button twice (translated WM_CHAR + key)."""
    for unit in utf16_units(text):
        post(hwnd, WM_CHAR, unit, 1)
        time.sleep(delay)


def post_key(hwnd: int, key, delay: float = 0.01) -> None:
    """Key press as posted WM_KEYDOWN/WM_KEYUP (goes through TranslateMessage).
    Space is a single WM_CHAR, see post_chars."""
    vk = resolve_key(key)
    if vk == VK["space"]:
        post_chars(hwnd, " ", delay=delay)
        return
    post(hwnd, WM_KEYDOWN, vk, key_lparam(vk, False))
    time.sleep(delay)
    post(hwnd, WM_KEYUP, vk, key_lparam(vk, True))
    time.sleep(delay)


def post_key_down(hwnd: int, key) -> None:
    """Key-down only, for menus: the menu window can be gone before a key-up."""
    vk = resolve_key(key)
    post(hwnd, WM_KEYDOWN, vk, key_lparam(vk, False))


def post_app_active(main_hwnd: int) -> None:
    """Tell one Access instance that it is the active application.  Nothing is
    activated: foreground and focus of other processes stay as they are."""
    post(main_hwnd, WM_ACTIVATEAPP, 1, 0)


def post_scroll_page(hwnd: int, horizontal: bool, forward: bool) -> None:
    """Scroll a form window by one page, like a click into its scroll bar."""
    post(hwnd, WM_HSCROLL if horizontal else WM_VSCROLL, SB_PAGE_FORWARD if forward else SB_PAGE_BACK, 0)


def post_left_down(hwnd: int, x: int, y: int, double: bool = False) -> None:
    """Press the left button at client coordinates (cursor not moved).  double: the
    second press of a double click.  Afterwards see needs_left_up.

    Send it to the outermost OForm window, for rows of a continuous subform to its
    OFormChild, for a datasheet to its OGrid."""
    lparam = pack_point(x, y)
    if double:
        post(hwnd, WM_LBUTTONDBLCLK, MK_LBUTTON, lparam)
        return
    post(hwnd, WM_MOUSEMOVE, 0, lparam)
    time.sleep(0.05)
    post(hwnd, WM_LBUTTONDOWN, MK_LBUTTON, lparam)


def needs_left_up(hwnd: int) -> bool:
    """Whether Access still waits for the button-up after a processed post_left_down.

    The real button is not pressed, so Access usually completes the click on the
    posted button-down: MouseDown, MouseUp and Click have run, and a button-up would
    fire MouseUp again, for text boxes and labels Click as well.  Only text and combo
    boxes of a hidden Access keep the mouse capture and fire MouseUp and Click on the
    button-up; so do the cells of a hidden datasheet, without capture (found by
    experiment, Access 365)."""
    info = GUITHREADINFO()
    info.cbSize = ctypes.sizeof(GUITHREADINFO)
    if not is_window(hwnd) or not _user32.GetGUIThreadInfo(window_thread_pid(hwnd)[0], ctypes.byref(info)):
        return False
    if info.hwndCapture:
        return _user32.GetAncestor(info.hwndCapture, GA_ROOT) == _user32.GetAncestor(hwnd, GA_ROOT)
    return class_name(hwnd) == "OGrid" and not is_visible(hwnd)


def post_left_up(hwnd: int, x: int, y: int) -> None:
    """Release the left button; only if needs_left_up."""
    post(hwnd, WM_LBUTTONUP, 0, pack_point(x, y))


def post_right_click(hwnd: int, x: int, y: int) -> None:
    """Right click at client coordinates, same windows as post_left_down.  Without
    WM_RBUTTONUP: Access fires MouseDown and MouseUp on the posted button-down
    already, a button-up would fire MouseUp a second time (found by experiment)."""
    lparam = pack_point(x, y)
    post(hwnd, WM_MOUSEMOVE, 0, lparam)
    time.sleep(0.05)
    post(hwnd, WM_RBUTTONDOWN, MK_RBUTTON, lparam)


# -- dialogs ----------------------------------------------------------------------------------

def text_timeout(hwnd: int, timeout_ms: int = 1000) -> Optional[str]:
    """Window text via WM_GETTEXT (works for edit controls of other processes)."""
    res = ctypes.c_size_t()
    if not _user32.SendMessageTimeoutW(hwnd, WM_GETTEXTLENGTH, 0, 0, SMTO_ABORTIFHUNG, timeout_ms,
                                       ctypes.byref(res)):
        return None
    buf = ctypes.create_unicode_buffer(res.value + 1)
    ok = _user32_ptr.SendMessageTimeoutW(hwnd, WM_GETTEXT, res.value + 1, ctypes.addressof(buf),
                                         SMTO_ABORTIFHUNG, timeout_ms, ctypes.byref(res))
    return buf.value if ok else None


def dialog_info(hwnd: int) -> dict:
    """Readable content of a dialog: title, static texts, buttons (text, id, name), edit fields.

    Button captions are localized ('&Ja'); identify buttons by id."""
    info = {"hwnd": hwnd, "class": class_name(hwnd), "title": window_text(hwnd),
            "texts": [], "buttons": [], "edits": []}
    for child in child_windows(hwnd):
        if not child["visible"]:
            continue
        cls = child["class"]
        if cls == "Button":
            control_id = _user32.GetDlgCtrlID(child["hwnd"])
            info["buttons"].append({"hwnd": child["hwnd"], "text": child["text"], "id": control_id,
                                    "name": button_name(control_id),
                                    "enabled": bool(_user32.IsWindowEnabled(child["hwnd"]))})
        elif cls == "Static" and child["text"]:
            info["texts"].append(child["text"])
        elif cls == "Edit":
            info["edits"].append({"hwnd": child["hwnd"], "text": text_timeout(child["hwnd"])})
    return info


def click_dialog_button(button_hwnd: int) -> None:
    post(button_hwnd, BM_CLICK, 0, 0)


def post_dialog_command(dialog_hwnd: int, command_id: int) -> None:
    post(dialog_hwnd, WM_COMMAND, command_id, 0)
