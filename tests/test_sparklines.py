"""Sparklines (§4.24): read with their data from another sheet, laid out in their cells, drawn in
HTML; what cannot be read or drawn is reported."""

import pytest
from capture import sparklines as suite

import sheetmosaic
from tests.workbooks import rewrite

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("sparklines")
    suite.build(folder)
    return folder / "sparklines.xlsx"


def test_a_group_is_read_with_its_data_from_another_sheet(built):
    sheet = sheetmosaic.read(built, "Sparklines")
    group = sheet.sparkline_groups[0]
    assert group.sparklines == (("Data!A1:F1", "B3"),)
    assert (group.type, group.color_series) == ("line", suite.ROLES["series"])
    assert group._values == ((3.0, 1.0, 4.0, 1.0, 5.0, 9.0),)
    assert "sparkline" not in {n.code for n in sheet.notices}


def test_a_line_and_its_markers_are_placed_in_the_plot_area(built):
    rendered = sheetmosaic.read(built, "Sparklines", platform="windows", ref="A1:K36").layout(
        "excel"
    )
    draw = next(d for d in rendered.sparklines if d.cell == (3, 2))
    column = next(c for c in rendered.columns if c.index == 2)
    assert draw.left == column.x_pt + 2.25
    [line] = draw.lines
    # six slots: the points at their centers, 9 at the top and 1 at the bottom
    slot = draw.width / 6
    assert [round(x - draw.left, 6) for x, _ in line] == [
        round((k + 0.5) * slot, 6) for k in range(6)
    ]
    assert min(y for _, y in line) == draw.top
    assert max(y for _, y in line) == draw.top + draw.height


def test_html_draws_the_sparklines_and_other_outputs_report_them(built):
    sheet = sheetmosaic.read(built, "Sparklines", ref="A1:K36")
    page = sheetmosaic.render(sheet.layout("excel"), "html")
    assert '<svg class="sm-sparklines"' in page
    assert f'stroke="#{suite.ROLES["series"]}"' in page
    text = {n.code for n in sheetmosaic.notices(sheet.layout("characters"), "text")}
    assert "sparkline" in text


def test_data_that_cannot_be_read_is_reported(built, tmp_path):
    path = tmp_path / "missing.xlsx"
    path.write_bytes(built.read_bytes())
    rewrite(path, "xl/worksheets/sheet1.xml", lambda t: t.replace("Data!A1:F1", "Missing!A1:F1"))
    sheet = sheetmosaic.read(path, "Sparklines")
    [notice] = [n for n in sheet.notices if n.code == "sparkline.data"]
    assert notice.count == sum(1 for c in suite.CASES for d in c.data if d == "positive")
    assert None in sheet.sparkline_groups[0]._values
