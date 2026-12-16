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
"""The largest distance of a member's box edge from Excel's, in points. The largest, 1.13 on both
platforms, are edges of members turned 20 to 30 degrees, which Excel anti-aliases over a pixel
more than the layout's box, and on the Mac the members of groups three deep."""
AREA = 0.09
"""The largest share by which a member's area differs; the largest, 8.6% on Windows, is a member
turned in a group scaled unevenly."""
OUTLIERS = {("mac", "scaled both ways: member"): (3.0, 0.36)}
"""Beyond the tolerances, each with its own bounds (edge, area): on the Mac a member of a group
scaled unevenly inside a group scaled the other way draws 7 points tall where Windows and the
layout give it 9.4 (no rule yet)."""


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
    edges, areas, outliers = [], [], 0
    for row in rows:
        got = shown(rendered, _region(rendered, row["region"])).get(row["object"])
        assert got is not None, (platform, row["object"])
        near = [abs(got[i] - float(row[c])) for i, c in enumerate(suite.COLUMNS[6:10])]
        share = abs(got[4] - float(row["area"])) / float(row["area"])
        edge, area = OUTLIERS.get((platform, row["object"]), (EDGE, AREA))
        outliers += (platform, row["object"]) in OUTLIERS
        assert max(near) <= edge, (platform, row["object"], near)
        assert share <= area, (platform, row["object"], share)
        edges += near
        areas.append(share)
    REPORT[f"group_nesting ({platform})"] = (
        f"group_nesting, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(areas)} "
        f"members of nested groups where Excel shows them, edges within {max(edges):.2f} pt "
        f"(median {statistics.median(edges):.2f}); {outliers} named outliers"
    )
