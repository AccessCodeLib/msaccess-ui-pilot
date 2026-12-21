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
