"""
Which control lies at a point of a form: hit test through IAccessible.

``Left``/``Top`` and ``accLocation`` of a control keep reporting the design
position when anchoring moves or stretches it in a larger window (found by
experiment, Access 365).  ``accHitTest`` of the form window knows what really
is at a point, but returns an object without the control name.  Its
``accLocation`` is the same design rectangle the control itself reports, so
rectangles identify controls.

``accLocation`` does include the scroll position of the form.
"""

from typing import Any, Optional

from . import win32 as w32
from .geometry import Rect

DISPID_ACC_LOCATION = -5015
DISPID_ACC_HIT_TEST = -5017


def _location(ole: Any, child: int) -> Rect:
    import pythoncom

    out_long = (pythoncom.VT_BYREF | pythoncom.VT_I4, 2)
    return tuple(ole.InvokeTypes(DISPID_ACC_LOCATION, 0, pythoncom.DISPATCH_METHOD, (pythoncom.VT_EMPTY, 0),
                                 (out_long,) * 4 + ((pythoncom.VT_VARIANT, 17),), 0, 0, 0, 0, child))


class FormHitTest:
    """Hit test for one form window; rectangles and points in its client pixels.
    Use it on the thread that created it."""

    def __init__(self, hwnd: int):
        import pythoncom

        self._origin = w32.client_to_screen(hwnd, 0, 0)
        ptr = w32.accessible_pointer(hwnd)
        if not ptr:
            raise RuntimeError("the form window has no accessible object")
        try:
            # ObjectFromAddress adds its own reference
            self._root = pythoncom.ObjectFromAddress(ptr, pythoncom.IID_IDispatch)
        finally:
            w32.release_pointer(ptr)

    def _to_client(self, rect: Rect) -> Rect:
        return rect[0] - self._origin[0], rect[1] - self._origin[1], rect[2], rect[3]

    def control_rect(self, ctl: Any) -> Rect:
        """Design rectangle of a control, moved by the scroll position."""
        return self._to_client(_location(ctl._oleobj_, 0))

    def rect_at(self, x: int, y: int) -> Optional[Rect]:
        """control_rect of the control at a point, None if there is none."""
        import pythoncom

        try:
            hit = self._root.Invoke(DISPID_ACC_HIT_TEST, 0, pythoncom.DISPATCH_METHOD, True,
                                    self._origin[0] + x, self._origin[1] + y)
            if hit is None or isinstance(hit, int):  # nothing, or the form itself
                return None
            return self._to_client(_location(getattr(hit, "_oleobj_", hit), 0))
        except pythoncom.com_error:
            return None
