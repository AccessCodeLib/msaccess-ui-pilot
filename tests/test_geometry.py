"""
Pure tests for msaccess_ui_pilot.geometry (where to click a control).

No Access, no windows: the functions only compute.

Run with:
    python -m pytest tests/test_geometry.py
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from msaccess_ui_pilot import geometry as g  # noqa: E402


@pytest.mark.parametrize("twips, dpi, px", [(1440, 96, 96), (1440, 144, 144), (1440, 192, 192), (0, 96, 0),
                                            (15, 96, 1), (2000, 96, 133)])
def test_twips_to_px(twips, dpi, px):
    assert g.twips_to_px(twips, dpi) == px


def test_sections_sorted_by_top_then_height():
    """A missing header has height 0 at the same top as the detail; it must
    still come first, and a missing footer (height 0 at the bottom) last."""
    header, detail, footer = (11, (0, 0, 500, 0)), (12, (0, 0, 500, 300)), (13, (0, 300, 500, 0))
    result = g.classify_sections([footer, detail, header])
    assert result == {"header": header, "detail": detail, "footer": footer}


def test_sections_need_exactly_three():
    with pytest.raises(RuntimeError, match="expected 3"):
        g.classify_sections([(1, (0, 0, 10, 10)), (2, (0, 10, 10, 10))])


def test_section_name():
    assert [g.section_name(i) for i in (0, 1, 2)] == ["detail", "header", "footer"]
    with pytest.raises(ValueError):
        g.section_name(3)


def test_control_point_adds_section_offset():
    # header section at (0, 0), detail at (0, 40): control 1000/600 twips, 2000x300
    assert g.control_point((0, 40, 500, 200), 1000, 600, 2000, 300, 96) == (133, 40 + 50)


def test_control_point_fractions():
    assert g.control_point((10, 0, 500, 200), 0, 0, 1440, 1440, 96, x_frac=0, y_frac=1) == (10, 96)


def test_continuous_row_point():
    """Row 3 while record 1 is current: two detail heights further down.
    CurrentSectionTop already contains the detail offset, x does not."""
    x, y = g.continuous_row_point((0, 67, 500, 270), 1000, 60, 2000, 300, 96,
                                  row=3, current_record=1, current_section_top=1005, detail_height=360)
    assert (x, y) == (133, 129)


def test_continuous_row_point_above_current():
    _, y = g.continuous_row_point((0, 67, 500, 270), 1000, 60, 2000, 300, 96,
                                  row=1, current_record=2, current_section_top=1365, detail_height=360)
    assert y == g.twips_to_px(1005 + 210, 96)


def test_row_outside_detail_area_is_refused():
    with pytest.raises(g.RowNotVisible, match="row 20"):
        g.continuous_row_point((0, 67, 500, 270), 1000, 60, 2000, 300, 96,
                               row=20, current_record=1, current_section_top=1005, detail_height=360)


def test_grid_cell_point():
    # current cell edit window at (100, 50) 80x20, rows 22 px apart
    assert g.grid_cell_point((100, 50, 80, 20), 22, row=5, current_row=3) == (140, 50 + 44 + 10)
    assert g.grid_cell_point((100, 50, 80, 20), 22, row=1, current_row=3) == (140, 50 - 44 + 10)


def test_grid_cell_point_needs_pitch():
    with pytest.raises(ValueError):
        g.grid_cell_point((100, 50, 80, 20), 0, row=5, current_row=3)


def test_point_in_rect():
    assert g.point_in_rect(10, 10, (10, 10, 5, 5))
    assert not g.point_in_rect(15, 10, (10, 10, 5, 5))


def test_outermost_form_of_a_subform():
    chain = [(5, "OFormChild"), (4, "OFormSub"), (3, "OForm"), (2, "MDIClient"), (99, "OForm")]
    assert g.outermost_form(chain) == 3


def test_outermost_form_none_without_oform():
    assert g.outermost_form([(5, "OGrid"), (2, "MDIClient")]) is None


# -- find_control: anchored and covered controls ---------------------------------------------

def _surface(*placed):
    """Hit test of a fake form: (design rect, real rect) pairs, the topmost first."""
    def rect_at(x, y):
        return next((design for design, real in placed if g.point_in_rect(x, y, real)), None)
    return rect_at


def test_find_control_that_did_not_move():
    check = (100, 50, 40, 56)
    assert g.find_control(_surface((check, check)), check) == check


def test_find_control_shifted_by_equal_shares():
    # numbers of a real form: three lists share 274 px, 496 px more width
    lists = [((8, y, 1904, 120), (8, y + k * 91, 2400, 211)) for k, y in enumerate((518, 711, 904))]
    checks = [((1664, y, 40, 56), (2160, y + k * 91, 40, 56)) for k, y in enumerate((453, 646, 839))]
    for design, real in checks:
        assert g.find_control(_surface(*lists, *checks), design, extra=(496, 274), stretching=(3, 3)) == real


def test_find_control_at_an_unexpected_place():
    design, real = (100, 50, 40, 40), (237, 163, 40, 40)
    assert g.find_control(_surface((design, real)), design, extra=(300, 300)) == real


def test_find_control_stretched():
    design, real = (100, 50, 200, 40), (100, 50, 500, 40)
    assert g.find_control(_surface((design, real)), design, extra=(300, 0), stretching=(1, 0)) == real


def test_find_control_covered():
    check, label = (100, 50, 32, 40), (5, 50, 60, 40)
    surface = _surface((label, (5, 50, 600, 40)), (check, check))
    assert g.find_control(surface, check, extra=(400, 0), stretching=(1, 0)) is None


def test_find_control_partly_covered_uses_the_free_part():
    check, label = (100, 50, 40, 40), (5, 50, 60, 40)
    x, y, width, height = g.find_control(_surface((label, (5, 50, 120, 40)), (check, check)), check)
    assert (x, y, width, height) == (125, 50, 15, 40)


def test_continuous_row_with_horizontal_scrolling():
    x, _ = g.continuous_row_point((38, 0, 1000, 500), 6000, 0, 300, 300, 192, row=1, current_record=1,
                                    current_section_top=0, detail_height=400, section_left=-4327)
    assert x == g.twips_to_px(-4327 + 6150, 192)
