"""
Geometry for focus-free form automation: where to click a control.

Pure functions, no Win32 and no COM -- the callers pass in what they read from
the object model (twips) and from the window tree (pixels).

Rules (found by experiment, Access 365, single/continuous/datasheet forms):

- Every form window (``OForm``; a subform is an ``OFormChild``) has three
  ``OFormSub`` section windows: header, detail, footer.  A missing section has
  height 0.  Sorting the three by (top, height) gives header, detail, footer.
- A click goes to the outermost ``OForm`` window, in its client coordinates;
  section and subform windows ignore mouse messages.
- Control position: section offset + twips * DPI / 1440.
- Continuous form: ``Form.CurrentSectionTop`` (twips, form client area) is the
  top of the current record's detail row, so row r starts at
  ``CurrentSectionTop + (r - CurrentRecord) * DetailHeight``.
  ``CurrentSectionTop`` refers to the section that has the focus: compute row
  points before the focus moves into the header or footer.
- Anchored controls: in a window larger than the design, Access moves and
  stretches them, but Left/Top keep the design values.  Several controls that
  stretch in the same direction in one layout share the additional space
  equally.  A control without such an anchor is pushed aside by stretched
  neighbors in its layout.  ``find_control`` looks for the real place with a
  hit test.  Rows of a continuous form only grow in width, and a control
  reports the same rectangle in every row.
- Datasheet: the current cell is where the shared edit window (``OKttbx``)
  sits; other cells are found from its rectangle and the row pitch.
"""

import time
from typing import Callable, Iterable, Optional

TWIPS_PER_INCH = 1440

# Control.Section values
SECTION_NAMES = {0: "detail", 1: "header", 2: "footer"}

Rect = tuple[int, int, int, int]  # x, y, width, height (pixels, form client coordinates)


class RowNotVisible(RuntimeError):
    """The requested record row lies outside the visible detail area.

    Bring it into view with a precondition (Bookmark or SelTop) instead of
    clicking next to it."""


class ControlNotReachable(RuntimeError):
    """The control is nowhere at the surface of the form: covered by another
    control, invisible or on another tab page.  A user could not click it."""


def twips_to_px(twips: float, dpi: int) -> int:
    return round(twips * dpi / TWIPS_PER_INCH)


def classify_sections(sections: Iterable[tuple[int, Rect]]) -> dict[str, tuple[int, Rect]]:
    """Map the three OFormSub windows of a form to header, detail, footer.

    sections: (hwnd, rect) pairs, rect in client coordinates of the form window."""
    ordered = sorted(sections, key=lambda item: (item[1][1], item[1][3]))
    if len(ordered) != 3:
        raise RuntimeError(f"expected 3 section windows (OFormSub), found {len(ordered)}")
    return dict(zip(("header", "detail", "footer"), ordered))


def section_name(section_index: int) -> str:
    try:
        return SECTION_NAMES[section_index]
    except KeyError:
        raise ValueError(f"control section {section_index} is not header, detail or footer") from None


def control_point(section_rect: Rect, left: float, top: float, width: float, height: float, dpi: int,
                  x_frac: float = 0.5, y_frac: float = 0.5) -> tuple[int, int]:
    """Point inside a control of a single form (or a header/footer control), in
    client coordinates of the form window.  left/top/width/height in twips."""
    sx, sy, _, _ = section_rect
    return (sx + twips_to_px(left + width * x_frac, dpi),
            sy + twips_to_px(top + height * y_frac, dpi))


def continuous_row_point(detail_rect: Rect, left: float, top: float, width: float, height: float, dpi: int,
                         row: int, current_record: int, current_section_top: float, detail_height: float,
                         x_frac: float = 0.5, y_frac: float = 0.5,
                         section_left: Optional[float] = None) -> tuple[int, int]:
    """Point inside a detail control of record row `row` (1-based position) of a
    continuous form, in client coordinates of the form window.

    current_section_top is in twips relative to the form client area, so the
    detail offset is already part of it.  section_left (CurrentSectionLeft) is
    the same for x and includes horizontal scrolling; without it x adds the
    offset of the section window."""
    sx, sy, _, sh = detail_rect
    row_top = current_section_top + (row - current_record) * detail_height
    if section_left is None:
        x = sx + twips_to_px(left + width * x_frac, dpi)
    else:
        x = twips_to_px(section_left + left + width * x_frac, dpi)
    y = twips_to_px(row_top + top + height * y_frac, dpi)
    if not sy <= y < sy + sh:
        raise RowNotVisible(f"row {row} is not visible (y={y}, detail area {sy}..{sy + sh})")
    return x, y


def grid_cell_point(edit_rect: Rect, row_pitch: int, row: int, current_row: int) -> tuple[int, int]:
    """Center of the datasheet cell in row `row` and the column of the current
    cell, in client coordinates of the OGrid window.

    edit_rect: rectangle of the edit window (OKttbx) in the current cell;
    row_pitch: distance between two rows, measured from the edit window one
    record further."""
    if row_pitch <= 0:
        raise ValueError(f"row pitch must be positive, got {row_pitch}")
    x, y, width, height = edit_rect
    return x + width // 2, y + (row - current_row) * row_pitch + height // 2


def point_in_rect(x: int, y: int, rect: Rect) -> bool:
    rx, ry, rw, rh = rect
    return rx <= x < rx + rw and ry <= y < ry + rh


def _steps(size: int) -> list[float]:
    return [size * 0.5, size * 0.15, size * 0.85]


def _shifts(extra: int, stretching: int) -> list[int]:
    """Likely shifts first: none, all, or equal shares of the additional space."""
    shares = [round(extra * k / stretching) for k in range(1, stretching)] if stretching > 1 else []
    return list(dict.fromkeys([0, extra, *shares]))


def _edge(is_target: Callable[[int], bool], start: int, limit: int) -> int:
    """Last position from start towards limit that still is on the control."""
    inside, outside = start, limit + (1 if limit >= start else -1)
    while abs(outside - inside) > 1:
        middle = (inside + outside) // 2
        if is_target(middle):
            inside = middle
        else:
            outside = middle
    return inside


def find_control(rect_at: Callable[[int, int], Optional[Rect]], design: Rect, extra: tuple[int, int] = (0, 0),
                 stretching: tuple[int, int] = (0, 0), timeout: float = 3.0,
                 place: Optional[Rect] = None) -> Optional[Rect]:
    """The clickable area of a control, None if it is not at the surface.

    rect_at: design rectangle of the control at a point (hit test);
    design: the rectangle rect_at reports for the wanted control; place: where
    it would be without anchoring, if that is somewhere else; extra: how much wider and
    higher the section is than its design; stretching: number of controls
    anchored to both sides (horizontally, vertically)."""
    left, top, width, height = place or design
    extra_x, extra_y = max(0, extra[0]), max(0, extra[1])
    right, bottom = left + width - 1 + extra_x, top + height - 1 + extra_y

    def on_control(x: int, y: int) -> bool:
        return rect_at(x, y) == design

    def points():
        for dy in _shifts(extra_y, stretching[1]):
            for dx in _shifts(extra_x, stretching[0]):
                for fy in _steps(height):
                    for fx in _steps(width):
                        yield int(left + dx + fx), int(top + dy + fy)
        if extra_x or extra_y:
            for y in range(top + height // 2, bottom + 1, max(4, height // 2)):
                for x in range(left + width // 2, right + 1, max(4, width // 2)):
                    yield x, y

    end = time.monotonic() + timeout
    for x, y in points():
        if on_control(x, y):
            x0 = _edge(lambda v: on_control(v, y), x, left)
            x1 = _edge(lambda v: on_control(v, y), x, right)
            y0 = _edge(lambda v: on_control(x, v), y, top)
            y1 = _edge(lambda v: on_control(x, v), y, bottom)
            return x0, y0, x1 - x0 + 1, y1 - y0 + 1
        if time.monotonic() > end:
            raise TimeoutError("the control was not found in time")
    return None


def outermost_form(chain: Iterable[tuple[int, str]]) -> Optional[int]:
    """The outermost OForm window in a parent chain.

    chain: (hwnd, class name) from the window itself upwards; the walk stops at
    the MDI client or the Access main window."""
    top = None
    for hwnd, cls in chain:
        if cls in ("MDIClient", "OMain"):
            break
        if cls == "OForm":
            top = hwnd
    return top
