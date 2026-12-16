"""The capture suite ``pivot_formats`` (a pivot table's own format against its cells' styles),
without Excel.

A table whose ``<formats>`` record fills its values red, which its cells' styles do not carry, is
shown on opening in its cells' styles on both platforms: the format is laid into the cells only
by a refresh, and nothing refreshes on opening. The layout reads the cells' styles and leaves the
format out, as Excel does (§4.20).
"""

import csv
import gzip

import pytest

pytest.importorskip("openpyxl")

from capture import pivot_formats as suite

import sheetmosaic
from sheetmosaic import CellRange
from tests.capture_report import REPORT

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "pivot_formats.tsv.gz",
}
BODY = CellRange.parse("B5:E11")
"""The table's lines below its header rows: the format's values and the row labels."""


def captured(platform):
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture for {platform} yet")
    with gzip.open(path, "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return {r["cell"]: r for r in csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE)}


def _fill(style):
    """A displayed style's solid fill, white where it has none (the screen's paper)."""
    spec = style.fill_spec
    return spec.foreground if spec is not None and spec.kind == "solid" else "FFFFFF"


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_excel_shows_a_pivot_tables_cells_in_their_own_styles_not_its_formats(platform, tmp_path):
    found = captured(platform)
    assert not [cell for cell, r in found.items() if r["screen"] == suite.RED]
    assert found[suite.OWN_NONE]["screen"] == "FFFFFF"
    assert found[suite.OWN_GREEN]["screen"] == found[suite.LABEL_GREEN]["screen"] == suite.GREEN
    (path,) = suite.build(tmp_path)
    rendered = sheetmosaic.read(path, sheet="Sheet", ref="A1:G13").layout("excel")
    mine = {
        (cell.row, cell.column): _fill(cell.display_style)
        for row in rendered.rows
        for cell in row.cells
        if (cell.row, cell.column) in BODY
    }
    theirs = {}
    for cell, record in found.items():
        where = CellRange.parse(cell)
        if (where.min_row, where.min_col) in BODY:
            theirs[(where.min_row, where.min_col)] = record["screen"]
    assert mine == theirs
    REPORT[f"pivot_formats ({platform})"] = (
        f"pivot_formats, Excel for {'Mac' if platform == 'mac' else 'Windows'}: a pivot table's "
        f"own format not shown on opening; {len(theirs)} cells in their own styles, as the "
        "layout draws them"
    )
