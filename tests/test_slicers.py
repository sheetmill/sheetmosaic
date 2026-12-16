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


def test_a_custom_style_s_part_not_drawn_is_reported(books, tmp_path):
    from capture.slicer_styles import _dxf, style_xml

    slicers, timelines = (tmp_path / "s.xlsx", tmp_path / "t.xlsx")
    slicers.write_bytes(books[0].read_bytes())
    timelines.write_bytes(books[1].read_bytes())
    hovered = {"Mine": {"hoveredSelectedItemWithData": _dxf(fill="FF0000")}}
    blocks = {"Mine": {"selectedTimeBlock": _dxf(fill="FF0000", border="000000")}}  # a border
    rewrite(slicers, "xl/styles.xml", lambda t: style_xml(t, "slicers", hovered))
    rewrite(timelines, "xl/styles.xml", lambda t: style_xml(t, "timelines", blocks, saved=True))
    rewrite(slicers, "xl/slicers/slicer1.xml", lambda t: t.replace("SlicerStyleLight1", "Mine", 1))
    rewrite(timelines, "xl/timelines/timeline1.xml",
            lambda t: t.replace("TimeSlicerStyleLight1", "Mine", 1))  # fmt: skip
    assert "slicer.style" in _codes(sheetmosaic.read(slicers, sheet="Sheet").layout("excel"))
    assert "timeline.style" in _codes(sheetmosaic.read(timelines, sheet="Sheet").layout("excel"))


def _in_style(books, tmp_path, elements):
    from capture.slicer_styles import style_xml

    path = tmp_path / "t.xlsx"
    path.write_bytes(books[1].read_bytes())
    rewrite(path, "xl/styles.xml",
            lambda t: style_xml(t, "timelines", {"Mine": elements}, saved=True))  # fmt: skip
    # T3, at months: a selection of several periods, with gaps between them
    rewrite(path, "xl/timelines/timeline1.xml",
            lambda t: t.replace('level="2" selectionLevel="2" style="TimeSlicerStyleLight1"',
                                'level="2" selectionLevel="2" style="Mine"'))  # fmt: skip
    return sheetmosaic.read(path, sheet="Sheet").layout("excel")


def test_a_custom_timeline_style_s_own_elements_are_drawn_unreported(books, tmp_path):
    from capture.slicer_styles import _dxf

    laid = _in_style(books, tmp_path, {
        "selectedTimeBlock": _dxf(fill="FFC000"), "unselectedTimeBlock": _dxf(fill="DDEBF7"),
        "selectedTimeBlockSpace": _dxf(fill="FFE699"), "selectionLabel": _dxf(font="C00000"),
        "timeLevel": _dxf(font="0070C0", bold=True),
    })  # fmt: skip
    assert "timeline.style" not in _codes(laid)
    [draw] = [d for d in laid.timelines if d.timeline.style == "Mine"]
    fills = [p.fill.color for p in draw.parts if p.fill is not None]
    assert {"FFC000", "DDEBF7", "FFE699"} <= set(fills)
    picked = [p for p in draw.parts if getattr(p.fill, "color", None) == "FFC000"]
    spaces = [p for p in draw.parts if getattr(p.fill, "color", None) == "FFE699"]
    assert len(picked) == 1
    # a space after every chosen tile, the last one's too, each inside or at the selection's end
    xs = [v for c, vs in picked[0].path if c != "close" for v in vs[0::2]]
    for space in spaces:
        x = min(v for c, vs in space.path if c != "close" for v in vs[0::2])
        assert min(xs) < x <= max(xs) + 0.5
    assert max(xs) <= max(v for c, vs in spaces[-1].path if c != "close" for v in vs[0::2])
    label, level = draw.text[-2:]
    assert (label.color, level.color, level.font.bold) == ("C00000", "0070C0", True)


def test_an_unset_block_draws_nothing_of_its_own(books, tmp_path):
    from capture.slicer_styles import _dxf

    laid = _in_style(books, tmp_path, {"selectedTimeBlock": _dxf(fill="FF0000")})
    [draw] = [d for d in laid.timelines if d.timeline.style == "Mine"]
    assert [p.fill.color for p in draw.parts if p.fill is not None] == ["FF0000"]


def test_a_style_no_one_defines_is_drawn_as_excel_draws_it_unreported(books, tmp_path):
    slicers = tmp_path / "s.xlsx"
    slicers.write_bytes(books[0].read_bytes())
    rewrite(slicers, "xl/slicers/slicer1.xml", lambda t: t.replace("SlicerStyleLight1", "Mine", 1))
    assert "slicer.style" not in _codes(sheetmosaic.read(slicers, sheet="Sheet").layout("excel"))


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


@pytest.fixture(scope="module")
def styled(tmp_path_factory):
    from capture import slicer_styles

    folder = tmp_path_factory.mktemp("slicer_styles")
    paths = dict(zip(slicer_styles.WINDOWS, slicer_styles.build(folder), strict=True))
    out = {}
    for window, path in paths.items():
        laid = sheetmosaic.read(path, sheet="Sheet", platform="windows").layout("excel")
        for draw in (*laid.slicers, *laid.timelines):
            item = getattr(draw, "slicer", None) or draw.timeline
            out[(window, item.style)] = draw
    return out


def _colors(draw):
    return [p.fill.color for p in draw.parts if p.fill is not None and hasattr(p.fill, "color")]


def test_a_custom_slicer_style_draws_what_its_elements_set(styled):
    # captured on both platforms (slicer_styles): the whole's border is the frame, the header's
    # line and every button's border where the button's element gives none; unset draws nothing
    every = styled[("slicers", "Every")]
    assert _colors(every)[0] == "F2F2F2"  # the whole's fill under everything
    assert _colors(every).count("7030A0") == 1 + 1 + 4 + 4  # band, header line, frame, buttons
    assert [r.font.bold for r in every.text[:1]] == [True]
    nothing = styled[("slicers", "Nothing")]
    assert _colors(nothing) == ["FFFFFF"]  # white, and nothing of its own
    assert not nothing.text[0].font.bold  # the caption bold only where the header says so
    assert styled[("slicers", "Header")].text[0].font.italic
    borders = styled[("slicers", "Borders")]
    assert "C00000" in _colors(borders)
    assert "00B0F0" in _colors(borders)


def test_a_style_no_one_defines_draws_excels_look_for_it(styled):
    missing = styled[("slicers_missing", "NoSuchStyle")]
    assert set(_colors(missing)) == {"FFFFFF", "4F81BD"}  # accent 1 of the suite's theme


def test_a_custom_timeline_style_draws_its_whole_and_header_only(styled):
    whole = styled[("timelines", "Whole")]
    assert _colors(whole)[0] == "FCE4D6"
    assert _colors(whole).count("C65911") == 4 + 1  # the frame and the header's line (Windows)
    assert _colors(styled[("timelines", "Nothing")]) == []  # clear: no blocks, no selection
