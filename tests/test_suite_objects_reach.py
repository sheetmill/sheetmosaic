"""The capture suite ``objects_reach`` (objects on a sheet of no value and past a sheet's values,
over columns and rows of their own sizes, §4.22), without Excel.

The workbooks are built and laid out with sheetmosaic; each object is one solid color, so its box
and area are the drawn box's, compared with ``tests/captures/objects_reach.tsv`` (Excel for Mac)
and ``tests/captures/windows/objects_reach.tsv`` (Excel for Windows) in the tolerances of the
suite ``drawing_layers``.
"""

import csv

import pytest
from capture import objects_reach as suite

import sheetmosaic
from tests.test_suite_drawing_layers import EDGE

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "objects_reach.tsv",
}
AREA = 0.06
"""The largest share by which an object's area differs from Excel's, as in ``drawing_layers``."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("objects_reach")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


def captured(platform, window):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        rows = csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE)
        return next(r for r in rows if r["window"] == window)


def boxes(path, platform):
    """Each role's box (left, top, right, bottom) in points from A1's corner, and its area."""
    rendered = sheetmosaic.read(path, platform=platform).layout("excel")
    columns = {c.index: c for c in rendered.columns}
    rows = {r.index: r for r in rendered.rows}
    # the range laid out starts at A1 in both windows: the absolute object, the values
    assert (min(columns), min(rows)) == (1, 1)
    drawn = []
    for draw in rendered.objects:
        name = (draw.picture if isinstance(draw, sheetmosaic.PictureDraw) else draw.shape).name
        box = (draw.left, draw.top, draw.left + draw.width, draw.top + draw.height)
        drawn.append(((name or "").rsplit(" ", 1)[0], box))
    found = {}
    for k, (role, box) in enumerate(drawn):
        area = (box[2] - box[0]) * (box[3] - box[1])
        for _, over in drawn[k + 1 :]:  # what a later object covers does not show (no overlaps
            w = min(box[2], over[2]) - max(box[0], over[0])  # among the later ones here)
            h = min(box[3], over[3]) - max(box[1], over[1])
            area -= max(w, 0.0) * max(h, 0.0)
        found[role] = (box, area)
    return found


@pytest.mark.excel
@pytest.mark.parametrize("window", suite.WINDOWS)
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_object_lies_where_excel_draws_it(built, platform, window):
    record = captured(platform, window)
    got = boxes(built[window], platform)
    for role in suite.ROLES:
        want = [float(v) for v in record[f"{role}_box"].split(",")]
        box, area = got[role]
        near = [abs(a - b) for a, b in zip(box, want, strict=True)]
        assert max(near) <= EDGE[platform], (platform, window, role, near)
        share = abs(area - float(record[f"{role}_area"])) / float(record[f"{role}_area"])
        assert share <= AREA, (platform, window, role, share)
