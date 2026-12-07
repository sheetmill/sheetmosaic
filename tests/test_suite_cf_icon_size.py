"""The capture suite ``cf_icon_size`` (an icon's size and place against the cell's font, row and
alignment, ARCHITECTURE.md §4.21), without Excel: the workbook reads back as built."""

import pytest
from capture import cf_icon_size as suite
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

import sheetmosaic

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_icon_size") / "cf_icon_size.xlsx"
    assert len(suite.build(path)) == len(suite.cases())
    return path


def _position(cell):
    letters, row = coordinate_from_string(cell)
    return row, column_index_from_string(letters)


def test_every_cell_takes_the_top_icon_in_its_font_and_alignment(built):
    sheet = sheetmosaic.read(built, platform="mac")
    rendered = sheet.layout("excel")
    heights = {r.index: r.height for r in sheet.rows}
    for case, slot, cell in suite.cases():
        row, column = _position(cell)
        icon = rendered.cell(row, column).icon
        assert (icon.icon_set, icon.index) == ("3TrafficLights1", 2), cell
        style = sheet.cell(row, column).style
        assert (style.font.name, style.font.size) == (slot.font, slot.size), cell
        assert style.v_align == slot.vertical, cell
        assert style.h_align == (slot.horizontal or "general"), cell
        assert heights[row] == case.row_height, cell


def test_the_groups_and_the_window():
    assert {c.group for c in suite.CASES} == {"sizes", "rows", "aligned", "faces"}
    assert len(suite.cases()) == 14 + 5 + 3 + 4 + 3
    spacers = sum(20 for c in suite.CASES if c.spacer)
    assert sum(c.row_height for c in suite.CASES) + spacers < 900  # one window at zoom 100
    rows = [suite.row_of(c) for c in suite.CASES]
    assert len(set(rows)) == len(rows)
    for case in suite.CASES:  # a spacer row holds no case
        assert not case.spacer or suite.row_of(case) - 1 not in rows


def test_every_cell_the_measuring_places_has_its_geometry_read():
    spacers = {f"C{suite.row_of(c) - 1}" for c in suite.CASES if c.spacer}
    assert len(spacers) == 2
    assert spacers <= set(suite.measured())
    assert {cell for _, _, cell in suite.cases()} <= set(suite.measured())


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_icon_size.tsv",
}


def _captured(platform):
    lines = [
        line
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    names = lines[0].split("\t")
    return {
        r["cell"]: r
        for r in (dict(zip(names, line.split("\t"), strict=True)) for line in lines[1:])
    }


def _box(record):
    left, right = float(record["icon_left"]), float(record["icon_right"])
    top, bottom = float(record["icon_top"]), float(record["icon_bottom"])
    return left, top, right - left, bottom - top


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_icon_is_square_and_grows_with_the_font_size(platform):
    captured = _captured(platform)
    sides = []
    for case, _, cell in suite.cases():
        if case.group == "sizes":
            _, _, width, height = _box(captured[cell])
            assert width == height, cell
            sides.append(width)
    assert sides == sorted(sides)
    assert sides[0] < 8
    assert sides[-1] > 40


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_row_height_and_the_face_leave_the_icon_s_size_alone(platform):
    captured = _captured(platform)
    by_case = {}
    for case, slot, cell in suite.cases():
        by_case.setdefault((case.group, case.name), []).append((slot, captured[cell]))
    at_11 = [_box(r)[2] for (group, name), cells in by_case.items() for _, r in cells
             if group == "rows" and name.startswith("11 pt") and "12 pt" not in name]  # fmt: skip
    faces = [_box(r)[2] for _, r in by_case[("faces", "20 pt")]]
    assert len(set(at_11)) == 1
    assert len(set(faces)) == 1


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_row_too_short_clips_the_icon_on_windows_and_not_on_the_mac(platform):
    captured = _captured(platform)
    for case, _, cell in suite.cases():
        if case.spacer:
            overflow = float(captured[cell]["overflow_above"])
            assert (overflow > 0) == (platform == "mac"), cell


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_icon_follows_the_vertical_alignment_and_stays_left(platform):
    captured = _captured(platform)
    tops = {}
    lefts = set()
    for case, slot, cell in suite.cases():
        if case.group == "aligned":
            left, top, _, _ = _box(captured[cell])
            lefts.add(left)
            if case.name == "vertical":
                tops[slot.vertical] = top
    assert tops["top"] < tops["center"] < tops["bottom"]
    assert len(lefts) == 1


FACE = (
    "Times New Roman and Arial at 20 pt draw the icon one unit higher than Calibri does: the face "
    "moves the icon, not its size, and three faces give no rule"
)
KNOWN = {("mac", "E27"): FACE, ("mac", "G27"): FACE, ("windows", "G27"): FACE}
"""Known deviations of ``icon_box``: (platform, cell) and the reason."""


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_icon_box_places_every_captured_icon(platform):
    from sheetmosaic._conditional_model import BAR_UNIT, icon_box

    unit = BAR_UNIT[platform]
    captured = _captured(platform)
    wrong = []
    for case, slot, cell in suite.cases():
        record = captured[cell]
        if (platform, cell) in KNOWN:
            continue
        if slot.horizontal == "left" and not record["text_left"]:
            continue  # the text starts under 2 pt after the icon: one run, not measured apart
        height = float(record["inside_height"]) + unit  # the cell, its gridline included
        left, top, side = icon_box(slot.size, slot.vertical, height, platform)
        got = (left - unit, top - unit, side)
        want = _box(record)
        tolerance = unit if slot.vertical == "center" else 0
        if abs(got[0] - want[0]) > 0 or abs(got[2] - want[2]) > 0:
            wrong.append((cell, "left or side", got, want))
        if abs(got[1] + got[2] - (want[1] + want[3])) > tolerance:  # the bottom
            wrong.append((cell, "bottom", got, want))
        if not case.spacer and abs(got[1] - want[1]) > tolerance:  # a short row's top is cut
            wrong.append((cell, "top", got, want))
    assert wrong == [], "\n".join(map(str, wrong))


def test_the_known_deviations_are_still_deviations():
    from sheetmosaic._conditional_model import BAR_UNIT, icon_box

    for platform, cell in KNOWN:
        slot = next(s for _, s, c in suite.cases() if c == cell)
        record = _captured(platform)[cell]
        unit = BAR_UNIT[platform]
        _, top, _ = icon_box(
            slot.size, slot.vertical, float(record["inside_height"]) + unit, platform
        )
        assert top - unit != _box(record)[1], (platform, cell)


@pytest.mark.excel
def test_left_aligned_text_starts_after_the_icon_where_excel_starts_it(built):
    # The run's start is its pen position, the capture's its ink: within the digit's side
    # bearing (under a point). Only the Mac's capture holds the text apart from the icon.
    from sheetmosaic._conditional_model import BAR_UNIT

    captured = _captured("mac")
    rendered = sheetmosaic.read(built, platform="mac").layout("excel")
    starts = {}
    for row in rendered.rows:
        for run in row.runs:
            starts[run.source] = run.x - rendered.columns[run.source[1] - 3].x_pt
    for _, slot, cell in suite.cases():
        if slot.horizontal == "left":
            want = float(captured[cell]["text_left"]) + BAR_UNIT["mac"]
            assert abs(starts[_position(cell)] - want) < 1, cell
