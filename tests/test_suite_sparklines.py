"""The capture suite ``sparklines`` (how Excel draws sparklines in their cells, §4.24), without
Excel.

The workbook is built and laid out with sheetmosaic; each role's box (the series, negative
points, the axis, markers, high, low, first and last points) in each case's cell is compared
with Excel's in ``tests/captures/sparklines.tsv`` (Excel for Mac) and
``tests/captures/windows/sparklines.tsv`` (Excel for Windows).
"""

import csv
import statistics

import pytest
from capture import sparklines as suite

import sheetmosaic
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "sparklines.tsv",
}
EDGE = {"mac": 1.37, "windows": 1.52}
"""The largest distance of a role's box edge from Excel's, in points, but for ``KNOWN``. The
median is 0.72 on the Mac and 0.65 on Windows, 90% are within 1.14 and 1.10; within a device
pixel (0.5 and 0.75 points) lie 19 of the Mac's 52 roles and 31 of Windows' 53. The largest are
lines' series, which Excel draws up to a device pixel or two wider and taller than their points
and width give (its line's ends and anti-aliasing: no rule yet); columns, markers, highlighted
points and the axis lie within a device pixel or so."""
KNOWN = {
    ("mac", "line wide short", "series"): "the last point 1.7 pt right of its slot's center",
    ("mac", "line wide tall", "series"): "the last point 1.7 pt right of its slot's center",
}
"""Known deviations, with their evidence: in the Mac's wide cells (189 pt) Excel draws a line's
first point where the rule puts it (19.5 pt from the cell's left) and its last 1.7 points further
right (198.2 against 196.5), while the columns in the same cells fit within half a point: lines
on the Mac spread over more of the cell than columns (no rule yet)."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("sparklines")
    suite.build(folder)
    return folder / "sparklines.xlsx"


def captured(platform):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


def roles(draw, left, top):
    """Each role's box, as the measuring sees it, in points from the cell's top-left corner."""
    role = {rgb: name for name, rgb in suite.ROLES.items()}
    found = {}

    def add(name, x0, y0, x1, y1):
        box = found.get(name)
        found[name] = (
            (x0, y0, x1, y1) if box is None
            else (min(box[0], x0), min(box[1], y0), max(box[2], x1), max(box[3], y1))
        )  # fmt: skip

    half = draw.line_width / 2
    for line in draw.lines:
        for x, y in line:
            add(role[draw.color], x - half, y - half, x + half, y + half)
    for bar in draw.bars:
        add(role[bar.color], bar.left, bar.top, bar.left + bar.width, bar.top + bar.height)
    for mark in draw.markers:
        side = mark.size / 2
        add(role[mark.color], mark.x - side, mark.y - side, mark.x + side, mark.y + side)
    if draw.axis is not None:
        level, start, end, color = draw.axis
        add(role[color], start, level - 0.375, end, level + 0.375)
    return {k: (b[0] - left, b[1] - top, b[2] - left, b[3] - top) for k, b in found.items()}


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_role_is_drawn_where_excel_draws_it(built, platform):
    rendered = sheetmosaic.read(built, "Sparklines", platform=platform, ref="A1:K36").layout(
        "excel"
    )
    columns = {c.index: c for c in rendered.columns}
    rows = {r.index: r for r in rendered.rows}
    draws = {d.cell: d for d in rendered.sparklines}
    near = []
    for record in captured(platform):
        at = sheetmosaic.CellRange.parse(record["cell"])
        draw = draws[(at.min_row, at.min_col)]
        got = roles(draw, columns[at.min_col].x_pt, rows[at.min_row].y_pt)
        for role in suite.ROLES:
            want = record[f"{role}_box"]
            if not want:
                assert role not in got, (platform, record["case"], role)
                continue
            if (platform, record["case"], role) in KNOWN:
                continue
            box = got[role]
            off = max(abs(a - float(b)) for a, b in zip(box, want.split(","), strict=True))
            assert off <= EDGE[platform], (platform, record["case"], role, box, want)
            near.append(off)
    REPORT[f"sparklines ({platform})"] = (
        f"sparklines, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(near)} roles "
        f"drawn where Excel draws them, their edges within {max(near):.2f} pt (median "
        f"{statistics.median(near):.2f})"
    )
