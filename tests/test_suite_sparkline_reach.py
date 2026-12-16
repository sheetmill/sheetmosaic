"""The capture suite ``sparkline_reach`` (a sparkline past the sheet's values, §4.24), without
Excel: Excel draws a sparkline wherever its cell is, on both platforms."""

import csv

import pytest
from capture import sparkline_reach as suite

import sheetmosaic
from tests.test_suite_sparklines import EDGE, roles

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "sparkline_reach.tsv",
}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("sparkline_reach")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


def captured(platform, window):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        rows = csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE)
        return next(r for r in rows if r["window"] == window)


def drawn(path, platform):
    rendered = sheetmosaic.read(path, "Sparklines", platform=platform).layout("excel")
    columns = {c.index: c for c in rendered.columns}
    rows = {r.index: r for r in rendered.rows}
    return {
        d.cell: roles(d, columns[d.cell[1]].x_pt, rows[d.cell[0]].y_pt) for d in rendered.sparklines
    }


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_sparkline_past_the_values_extends_the_range_to_its_cell(built, platform):
    record = captured(platform, "past")
    box = drawn(built["past"], platform)[(12, 6)]["series"]
    want = [float(v) for v in record["series_box"].split(",")]
    assert max(abs(a - b) for a, b in zip(box, want, strict=True)) <= EDGE[platform]


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_sparkline_on_a_sheet_of_no_value_is_drawn(built, platform):
    # The range laid out is the cells the sheet's objects reach: here the sparkline's cell.
    record = captured(platform, "only")
    box = drawn(built["only"], platform)[(6, 4)]["series"]
    want = [float(v) for v in record["series_box"].split(",")]
    assert max(abs(a - b) for a, b in zip(box, want, strict=True)) <= EDGE[platform]
