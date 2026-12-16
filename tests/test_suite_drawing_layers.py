"""The capture suite ``drawing_layers`` (how Excel layers shapes, pictures and groups, §4.22),
without Excel.

The workbooks are built and laid out with sheetmosaic. Each object's frame is drawn in z-order
on a grid of half a point, so that what an object over it covers is not counted; the box and
area of what shows in its case's scan region are compared with Excel's in
``tests/captures/drawing_layers.tsv`` (Excel for Mac) and
``tests/captures/windows/drawing_layers.tsv`` (Excel for Windows).
"""

import csv
import math
import re
import statistics

import pytest
from capture import drawing_layers as suite

import sheetmosaic
from sheetmosaic._pass_pictures import frame
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "drawing_layers.tsv",
}
STEP = 0.5
"""The grid an object's frame is drawn on, in points: the Mac's device pixel."""
EDGE = {"mac": 1.01, "windows": 0.76}
"""The largest distance of a box's edge from Excel's, in points. On the Mac the median is 0 and
90% are within half a point (its device pixel, the grid it draws a frame on); the largest, 1.0,
are the narrow shapes turned 60 and 150 degrees, whose anti-aliased corners the measuring counts
in part. On Windows the median is 0, 90% are within 0.32 and the largest is a device pixel
(0.75). Measured from a row's top as the sheet places it, the first pixel row of the gridline
above it (§4.22)."""
AREA = 0.06
"""The largest share by which an object's area differs from Excel's: the median is 0 on both
platforms and 90% are within 3%; the largest, 5.85% on Windows, is the narrow shape turned 60
degrees, a fifth of whose area is its anti-aliased edge."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("drawing_layers")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


def captured(platform):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


def _corners(draw):
    found = frame(draw)
    cx, cy = found.left + found.width / 2, found.top + found.height / 2
    turn = math.radians(found.rotation)
    return [
        (
            cx + dx * found.width / 2 * math.cos(turn) - dy * found.height / 2 * math.sin(turn),
            cy + dx * found.width / 2 * math.sin(turn) + dy * found.height / 2 * math.cos(turn),
        )
        for dx, dy in ((-1, -1), (1, -1), (1, 1), (-1, 1))
    ]


def _inside(corners, x, y):
    sides = set()
    for (x1, y1), (x2, y2) in zip(corners, [*corners[1:], corners[0]], strict=True):
        cross = (x2 - x1) * (y - y1) - (y2 - y1) * (x - x1)
        if cross:
            sides.add(cross > 0)
    return len(sides) < 2


def _name(draw):
    found = draw.picture.name if isinstance(draw, sheetmosaic.PictureDraw) else draw.shape.name
    return re.sub(r" \d+$", "", found or "")  # the writer numbers each object's name


def shown(rendered, region):
    """Each object's box and area of what shows in ``region`` (left, top, right, bottom)."""
    corners = [_corners(draw) for draw in rendered.objects]
    boxes = [
        (min(x for x, _ in c), min(y for _, y in c), max(x for x, _ in c), max(y for _, y in c))
        for c in corners
    ]
    found = {}
    for k, draw in enumerate(rendered.objects):
        xs, ys = [p[0] for p in corners[k]], [p[1] for p in corners[k]]
        over = [
            c
            for c, b in zip(corners[k + 1 :], boxes[k + 1 :], strict=True)
            if b[0] < boxes[k][2]
            and b[2] > boxes[k][0]
            and b[1] < boxes[k][3]
            and b[3] > boxes[k][1]
        ]
        left, top = max(min(xs), region[0]), max(min(ys), region[1])
        right, bottom = min(max(xs), region[2]), min(max(ys), region[3])
        hits = [
            (x, y)
            for j in range(int((bottom - top) / STEP) + 1)
            for i in range(int((right - left) / STEP) + 1)
            for x, y in [(left + (i + 0.5) * STEP, top + (j + 0.5) * STEP)]
            if x < right and y < bottom and _inside(corners[k], x, y)
            if not any(_inside(c, x, y) for c in over)
        ]
        if hits:
            found[_name(draw)] = (
                min(x for x, _ in hits) - STEP / 2, min(y for _, y in hits) - STEP / 2,
                max(x for x, _ in hits) + STEP / 2, max(y for _, y in hits) + STEP / 2,
                len(hits) * STEP * STEP,
            )  # fmt: skip
    return found


def _region(rendered, cells):
    first, last = (sheetmosaic.CellRange.parse(c) for c in cells.split(":"))
    columns = {c.index: c for c in rendered.columns}
    rows = {r.index: r for r in rendered.rows}
    right = columns[last.min_col]
    bottom = rows[last.min_row]
    return (
        columns[first.min_col].x_pt, rows[first.min_row].y_pt,
        right.x_pt + right.width_pt, bottom.y_pt + bottom.height_pt,
    )  # fmt: skip


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_object_shows_where_excel_shows_it(built, platform):
    edges, areas = [], []
    for window in suite.WINDOWS:
        rendered = sheetmosaic.read(built[window], platform=platform, ref="A1:AN49").layout("excel")
        for row in captured(platform):
            if row["window"] != window:
                continue
            got = shown(rendered, _region(rendered, row["region"])).get(row["object"])
            if not row["area"]:
                assert got is None, (platform, window, row["object"])
                continue
            assert got is not None, (platform, window, row["object"])
            near = [abs(got[i] - float(row[c])) for i, c in enumerate(suite.COLUMNS[6:10])]
            share = abs(got[4] - float(row["area"])) / float(row["area"])
            assert max(near) <= EDGE[platform], (platform, window, row["object"], near)
            assert share <= AREA, (platform, window, row["object"], share)
            edges += near
            areas.append(share)
    REPORT[f"drawing_layers ({platform})"] = (
        f"drawing_layers, Excel for {'Mac' if platform == 'mac' else 'Windows'}: "
        f"{len(areas)} objects shown as Excel shows them, their edges within "
        f"{max(edges):g} pt (median {statistics.median(edges):g}), areas within "
        f"{max(areas):.1%}"
    )


def test_each_case_is_built_as_described(built):
    sheet = sheetmosaic.read(built["all"], platform="mac")
    names = {re.sub(r" \d+$", "", o.name or "") for o in (*sheet.pictures, *sheet.shapes)}
    assert names == set(suite.colors())
    assert all(s._drawn for s in sheet.shapes)
