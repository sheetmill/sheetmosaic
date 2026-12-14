"""Slicers and timelines: what the reader keeps and what the layout reports (§4.26).

How they are drawn is compared with Excel's in ``tests/test_suite_slicers.py``.
"""

import datetime as dt

import pytest

pytest.importorskip("openpyxl")

from capture import slicers as slicer_suite
from capture import timelines as timeline_suite

import sheetmosaic
from sheetmosaic import SlicerItem
from tests.workbooks import rewrite


@pytest.fixture(scope="module")
def books(tmp_path_factory):
    folder = tmp_path_factory.mktemp("slicer_books")
    return slicer_suite.build(folder)[1], timeline_suite.build(folder)[1]


def _codes(rendered):
    return {n.code for n in rendered.notices}


def test_a_slicer_keeps_its_cache_s_states_and_order(books):
    sheet = sheetmosaic.read(books[0], sheet="Sheet")
    first = sheet.slicers[1]
    assert (first.name, first.caption, first.style, first.columns, first.button_height) == (
        "S2", "City 2", "SlicerStyleLight1", 2, 19.0,
    )  # fmt: skip
    assert first.items == (
        SlicerItem("Boston", True, True), SlicerItem("Denver", True, False),
        SlicerItem("Miami", False, True), SlicerItem("Seattle", False, False),
    )  # fmt: skip
    rendered = sheet.layout("excel")
    assert len(rendered.slicers) == 6
    assert rendered.features["slicer"].count == 6
    assert "slicer.header" in _codes(rendered)


def test_a_timeline_keeps_its_level_selection_and_bounds(books):
    sheet = sheetmosaic.read(books[1], sheet="Sheet")
    first = sheet.timelines[3]
    assert (first.level, first.style) == ("days", "TimeSlicerStyleLight1")
    assert first.selection == (dt.date(2025, 3, 1), dt.date(2025, 6, 30))
    assert first.bounds == (dt.date(2025, 1, 1), dt.date(2027, 1, 1))
    rendered = sheet.layout("excel")
    assert rendered.features["timeline"].count == 8
    assert "timeline.parts" in _codes(rendered)


def test_a_timeline_s_placeholder_box_is_neither_a_shape_nor_reported(books):
    # each timeline's frame is read from its fallback, a text box Excel never draws
    sheet = sheetmosaic.read(books[1], sheet="Sheet")
    assert sheet.shapes == ()
    assert "drawing.shape" not in {n.code for n in sheet.notices}
    assert sheet.layout("excel").shapes == ()


def test_a_custom_style_is_drawn_in_excel_s_default_and_reported(books, tmp_path):
    slicers, timelines = (tmp_path / "s.xlsx", tmp_path / "t.xlsx")
    slicers.write_bytes(books[0].read_bytes())
    timelines.write_bytes(books[1].read_bytes())
    rewrite(slicers, "xl/slicers/slicer1.xml", lambda t: t.replace("SlicerStyleLight1", "Mine", 1))
    rewrite(timelines, "xl/timelines/timeline1.xml",
            lambda t: t.replace("TimeSlicerStyleLight1", "Mine", 1))  # fmt: skip
    assert "slicer.style" in _codes(sheetmosaic.read(slicers, sheet="Sheet").layout("excel"))
    assert "timeline.style" in _codes(sheetmosaic.read(timelines, sheet="Sheet").layout("excel"))


def test_a_view_without_its_frame_is_reported_and_not_drawn(books, tmp_path):
    slicers, timelines = (tmp_path / "s.xlsx", tmp_path / "t.xlsx")
    slicers.write_bytes(books[0].read_bytes())
    timelines.write_bytes(books[1].read_bytes())
    rewrite(
        slicers,
        "xl/drawings/drawing1.xml",
        lambda t: t.replace('slicer" name="S1"', 'slicer" name="X"', 1),
    )
    rewrite(
        timelines,
        "xl/drawings/drawing1.xml",
        lambda t: t.replace('timeslicer" name="T1"', 'timeslicer" name="X"', 1),
    )
    sheet = sheetmosaic.read(slicers, sheet="Sheet")
    assert len(sheet.slicers) == 5
    assert "slicer.unread" in {n.code for n in sheet.notices}
    sheet = sheetmosaic.read(timelines, sheet="Sheet")
    assert len(sheet.timelines) == 7
    assert "timeline.unread" in {n.code for n in sheet.notices}


def test_a_range_cuts_one_and_leaves_the_others_out(books):
    for path, kind in zip(books, ("slicer", "timeline"), strict=True):
        rendered = sheetmosaic.read(path, sheet="Sheet", ref="A1:C9").layout("excel")
        assert {f"{kind}.cut", f"{kind}.outside"} <= _codes(rendered)
