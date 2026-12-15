"""The capture suite ``group_nesting`` (where Excel places the members of nested groups, §4.22),
without Excel.

The workbook is built and laid out with sheetmosaic; each member's box and area of what shows in
its region are compared with ``tests/captures/group_nesting.tsv`` (Excel for Mac) and
``tests/captures/windows/group_nesting.tsv`` (Excel for Windows), as ``drawing_layers`` compares.
"""

import csv
import statistics

import pytest

pytest.importorskip("openpyxl")

from capture import group_nesting as suite

import sheetmosaic
from tests.capture_report import REPORT
from tests.test_suite_drawing_layers import _region, shown

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "group_nesting.tsv",
}
EDGE = 1.2
"""The largest distance of a member's box edge from Excel's, in points. On Windows the median is
0.27 and 90% are within 0.78; the largest, 1.13, are the edges of members turned 20 to 30
degrees, which Excel anti-aliases over a pixel more than the layout's box."""
AREA = 0.09
"""The largest share by which a member's area differs. On Windows the median is 1.7% and 90% are
within 4.3%; the largest, 8.6%, is a member turned in a group scaled unevenly."""
KNOWN = {
    "turned in turned: member",
    "turned 90 twice: member",
    "picture in a turned group: picture",
}
"""Known deviations: a member of a turned group inside another group, which Excel places up to 36
points from where the layout composes the two groups' turns (no rule yet; the layout's
composition holds for a member of one turned group, ``drawing_layers``, and for flips at every
level here)."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    return suite.build(tmp_path_factory.mktemp("group_nesting"))[0]


def captured(platform):
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture {path.name} yet")
    with path.open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_member_shows_where_excel_shows_it(built, platform):
    rows = captured(platform)
    rendered = sheetmosaic.read(built, platform=platform, ref="A1:AN40").layout("excel")
    edges, areas, known = [], [], 0
    for row in rows:
        got = shown(rendered, _region(rendered, row["region"])).get(row["object"])
        assert got is not None, (platform, row["object"])
        near = [abs(got[i] - float(row[c])) for i, c in enumerate(suite.COLUMNS[6:10])]
        share = abs(got[4] - float(row["area"])) / float(row["area"])
        if row["object"] in KNOWN:
            assert max(near) > EDGE, ("a known deviation now holds", row["object"])
            known += 1
            continue
        assert max(near) <= EDGE, (platform, row["object"], near)
        assert share <= AREA, (platform, row["object"], share)
        edges += near
        areas.append(share)
    REPORT[f"group_nesting ({platform})"] = (
        f"group_nesting, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(areas)} "
        f"members of nested groups where Excel shows them, edges within {max(edges):.2f} pt "
        f"(median {statistics.median(edges):.2f}); {known} known deviations"
    )
