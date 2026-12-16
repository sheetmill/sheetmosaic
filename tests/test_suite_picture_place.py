"""The capture suite ``picture_place`` (where Excel draws a picture for each anchor,
ARCHITECTURE.md §4.22), without Excel: the workbook reads back as built."""

import pytest
from capture import picture_place as suite

import sheetmosaic

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_place") / "picture_place.xlsx"
    suite.build(path)
    return path


def test_each_case_is_one_picture_in_its_own_color(built):
    sheet = sheetmosaic.read(built, platform="mac")
    assert [p.name for p in sheet.pictures] == [
        f"{c.name} {k}" for k, c in enumerate(suite.CASES, 1)
    ]
    shades = list(suite.colors().values())
    assert len(set(shades)) == len(shades)
    assert all(p.image is not None and p.image.data.startswith(b"\x89PNG") for p in sheet.pictures)


def test_no_region_corner_or_marker_is_hidden(built):
    from openpyxl.utils.cell import coordinate_from_string

    for cell in [*suite.measured(), *suite.MARKERS]:
        letters, row = coordinate_from_string(cell)
        assert row not in suite.HIDDEN_ROWS, cell
        assert letters != suite.HIDDEN_COLUMN, cell


def test_no_case_draws_the_markers_magenta():
    assert all(sum(abs(a - b) for a, b in zip(c, (255, 0, 255), strict=True)) > 120
               for c in suite.PALETTE)  # fmt: skip


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "picture_place.tsv",
}


def _captured(platform):
    lines = [
        line
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    names = lines[0].split("\t")
    records = (dict(zip(names, line.split("\t"), strict=True)) for line in lines[1:])
    return {(r["group"], r["case"]): r for r in records}


def _size(record):
    return (
        float(record["right"]) - float(record["left"]),
        float(record["bottom"]) - float(record["top"]),
    )


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_excel_draws_no_picture_of_no_size_or_wholly_hidden(platform):
    captured = _captured(platform)
    for key in [
        ("anchors", "from equal to to"),
        ("hidden_rows", "two-cell wholly in"),
        ("hidden_columns", "two-cell wholly in"),
    ]:
        assert captured[key]["left"] == "", key


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_hidden_row_shrinks_a_two_cell_box_and_leaves_a_one_cell_box_whole(platform):
    captured = _captured(platform)
    assert _size(captured[("hidden_rows", "two-cell spanning")])[1] == 30  # 45 less 15 hidden
    assert _size(captured[("hidden_rows", "one-cell spanning")])[1] == 45  # its own size
    pixel = {"mac": 0.5, "windows": 0.75}[platform]  # a size snaps to whole device pixels
    assert abs(_size(captured[("hidden_rows", "one-cell wholly in")])[1] - 5) < pixel
    width = _size(captured[("hidden_columns", "two-cell spanning")])[0]
    assert width == _size(captured[("anchors", "two-cell on corners")])[0] / 2  # one of two hidden


MARKER = (
    "its region's first cell, B2, lies under the B1 marker, whose fill covers the gridline the "
    "measure snaps to: the whole box reads a point high"
)
KNOWN = {("mac", "two-cell on corners"): MARKER}
"""Known deviations of the measured box: (platform, case) and the reason."""


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_layout_places_every_picture_where_excel_draws_it(built, platform):
    # The layout keeps exact points; Excel snaps to device pixels. Captured less laid out, over
    # the boxes besides KNOWN (21 on the Mac, 22 on Windows): left and right edges 0 at the
    # median, within a quarter point; top and bottom edges at the layout's at the median on both
    # platforms, measured from a row's top as the sheet places it (the first pixel row of its
    # gridline): on the Mac from 0 to +0.25 (the offsets of a quarter point snapped down), on
    # Windows from -0.75 to +0.25 (the size snapped apart from the corner).
    across = 0.25
    low, high = {"mac": (0.0, 0.25), "windows": (-0.75, 0.25)}[platform]
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform, ref="A1:AH36").layout("excel")
    placed = {p.picture.name: p for p in rendered.pictures}
    wrong = []
    for k, case in enumerate(suite.CASES, 1):
        record = captured[(case.group, case.name)]
        got = placed.get(f"{case.name} {k}")
        if (got is None) != (record["left"] == ""):
            wrong.append((case.name, "drawn", got is not None))
            continue
        if got is None or (platform, case.name) in KNOWN:
            continue
        edges = (got.left, got.top, got.left + got.width, got.top + got.height)
        want = tuple(float(record[k]) for k in ("left", "top", "right", "bottom"))
        dx = [w - e for w, e in zip(want[::2], edges[::2], strict=True)]
        dy = [w - e for w, e in zip(want[1::2], edges[1::2], strict=True)]
        if any(abs(d) > across for d in dx) or any(not low <= d <= high for d in dy):
            wrong.append((case.name, edges, want))
    assert wrong == [], "\n".join(map(str, wrong))


@pytest.mark.excel
def test_the_known_deviation_is_still_one(built):
    rendered = sheetmosaic.read(built, platform="mac", ref="A1:AH36").layout("excel")
    got = next(p for p in rendered.pictures if p.picture.name == "two-cell on corners 1")
    assert float(_captured("mac")[("anchors", "two-cell on corners")]["top"]) - got.top < -0.5


def test_the_windows_jobs_control_cell_lies_clear_of_every_picture(built):
    # The control's bottom gridline gives the job its gray: no picture may cover it.
    from capture.job import WINDOWS_OF

    control = WINDOWS_OF["picture_place"][0].control
    rendered = sheetmosaic.read(built, ref="A1:AH36", platform="windows").layout("excel")
    column = next(c for c in rendered.columns if c.index == ord(control[0]) - 64)
    edge = rendered.rows[int(control[1:])].y_pt  # the next row's top
    for draw in rendered.pictures:
        across = draw.left < column.x_pt + column.width_pt and column.x_pt < draw.left + draw.width
        assert not (across and draw.top <= edge <= draw.top + draw.height), draw.picture.name
