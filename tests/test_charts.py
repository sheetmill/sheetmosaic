"""Charts: their scales, their layout, what HTML draws and what is reported (§4.27)."""

import pytest

import sheetmosaic
from sheetmosaic import _chart_layout as rules

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.chart import (  # noqa: E402
    AreaChart,
    BarChart,
    BubbleChart,
    DoughnutChart,
    LineChart,
    PieChart,
    RadarChart,
    Reference,
    ScatterChart,
    Series,
    StockChart,
)
from openpyxl.chart.label import DataLabelList  # noqa: E402

from tests.workbooks import save  # noqa: E402

ROWS = [["", "North", "South"], ["Q1", 37, 45], ["Q2", 24, 58], ["Q3", 90, 49], ["Q4", 71, 81]]


def test_the_scale_starts_at_zero_and_takes_five_percent_of_headroom():
    assert rules.scale(24, 90, 8) == (0.0, 100.0, 20.0)
    assert rules.scale(24, 90, 10) == (0.0, 100.0, 10.0)


def test_narrow_data_start_half_its_range_below_and_scatter_five_percent():
    assert rules.raw_ends(9200, 9300) == (9150.0, 9300 + 0.05 * 150)
    low, high = rules.raw_ends(9200, 9300, below=0.05)
    assert low == pytest.approx(9195.0)
    assert high == pytest.approx(9305.0)


def test_data_crossing_zero_take_five_percent_past_each_end_and_negative_data_mirror():
    assert rules.raw_ends(-10, 30) == (-12.0, 32.0)
    assert rules.raw_ends(-90, -24) == (-94.5, 0.0)


def test_general_on_an_axis_is_written_in_nine_characters():
    # 500000000 takes nine characters and stays; 5000000000 takes ten and turns scientific
    assert rules.value_labels(0, 1e9, 5e8) == ["0", "500000000", "1E+09"]
    assert rules.value_labels(0, 1e10, 5e9) == ["0", "5E+09", "1E+10"]
    assert rules.format_label(0.25, "0%") == "25%"


def test_level_wrapped_and_turned_category_labels():
    font = rules.Font("Aptos Narrow", 9.0)
    assert rules.category_labels(["Q1", "Q2"], font, 60, "windows").angle == 0
    wrapped = rules.category_labels(["North America", "South America"], font, 40, "windows")
    assert wrapped.angle == 0
    assert wrapped.lines == 2
    turned = rules.category_labels(["Septentrional"] * 12, font, 20, "windows")
    assert turned.angle == 45


def _with_data(chart, ws, rows, pie=False):
    n = len(rows)
    chart.add_data(
        Reference(ws, min_col=2, min_row=1, max_col=2 if pie else len(rows[0]), max_row=n),
        titles_from_data=True,
    )
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n))
    return chart


def _book(tmp_path, make, rows=ROWS):
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    ws.add_chart(make(ws), "E2")
    return save(wb, tmp_path / "chart.xlsx")


def _render(path, to="html"):
    found = []
    page = sheetmosaic.render(path, to, on_notice=found.append)
    return page, {n.code: n for n in found}


@pytest.mark.parametrize("kind", ["column", "bar", "line", "pie"])
def test_openpyxl_s_charts_are_read_with_their_data_from_the_cells(tmp_path, kind):
    def make(ws):
        chart = {"column": BarChart, "bar": BarChart, "line": LineChart, "pie": PieChart}[kind]()
        if kind == "bar":
            chart.type = "bar"
        return _with_data(chart, ws, ROWS, pie=kind == "pie")

    sheet = sheetmosaic.read(_book(tmp_path, make))
    (chart,) = sheet.charts
    assert chart.kind == kind
    assert chart.reason is None
    assert chart.categories == ("Q1", "Q2", "Q3", "Q4")
    assert chart.series[0].name == "North"
    assert chart.series[0].values == (37.0, 24.0, 90.0, 71.0)


def test_a_scatter_chart_takes_its_x_values(tmp_path):
    rows = [["x", "y"], [1, 4], [2.5, 9], [4, 1]]

    def make(ws):
        chart = ScatterChart()
        xs = Reference(ws, min_col=1, min_row=2, max_row=4)
        chart.series.append(Series(Reference(ws, min_col=2, min_row=1, max_row=4), xs,
                                   title_from_data=True))  # fmt: skip
        return chart

    (chart,) = sheetmosaic.read(_book(tmp_path, make, rows)).charts
    assert chart.series[0].x_values == (1.0, 2.5, 4.0)


def test_html_draws_a_chart_as_svg_with_its_text_fitted(tmp_path):
    page, found = _render(_book(tmp_path, lambda ws: _with_data(BarChart(), ws, ROWS)))
    assert 'class="sm-chart"' in page
    assert 'lengthAdjust="spacingAndGlyphs"' in page
    assert ">North<" in page
    assert ">Q3<" in page
    assert "chart" not in found
    assert "drawing.chart" not in found


def test_the_texts_measured_for_a_chart_go_with_the_layout(tmp_path):
    sheet = sheetmosaic.read(_book(tmp_path, lambda ws: _with_data(BarChart(), ws, ROWS)))
    assert len(sheet.layout("excel").charts) == 1
    assert rules.width.cache_info().currsize == 0


def test_other_outputs_report_the_chart(tmp_path):
    _, found = _render(_book(tmp_path, lambda ws: _with_data(BarChart(), ws, ROWS)), "text")
    assert found["chart"].outcome == "omitted"


STOCK = [["", "High", "Low", "Close"], ["A", 40, 30, 35], ["B", 44, 33, 41], ["C", 39, 31, 33]]


@pytest.mark.parametrize("kind", ["area", "doughnut", "radar", "stock"])
def test_area_doughnut_radar_and_stock_charts_are_drawn(tmp_path, kind):
    def make(ws):
        chart = {"area": AreaChart, "doughnut": DoughnutChart, "radar": RadarChart,
                 "stock": StockChart}[kind]()  # fmt: skip
        return _with_data(chart, ws, STOCK if kind == "stock" else ROWS)

    path = _book(tmp_path, make, STOCK if kind == "stock" else ROWS)
    (chart,) = sheetmosaic.read(path).charts
    assert (chart.kind, chart.reason) == (kind, None)
    page, found = _render(path)
    assert 'class="sm-chart"' in page
    assert "drawing.chart" not in found
    (draw,) = sheetmosaic.read(path).layout("excel").charts
    points = draw._layout["points"]
    assert "s1.p1" in points
    if kind == "doughnut":  # the first series innermost, its slices as rings
        assert points["s1.p1"][2] < points["s2.p1"][2]
    if kind == "radar":  # the first category at the top of the web
        plot = draw._layout["plot"]
        assert points["s1.p1"][0] == pytest.approx(plot[0] + plot[2] / 2)


def test_data_labels_on_area_to_stock_charts_are_reported_not_drawn(tmp_path):
    def make(ws):
        chart = _with_data(DoughnutChart(), ws, ROWS)
        chart.dataLabels = DataLabelList(showVal=True)
        return chart

    (chart,) = sheetmosaic.read(_book(tmp_path, make)).charts
    assert chart.kind is None
    assert chart.reason == "data labels on doughnut charts"


def test_a_kind_not_drawn_is_reported_with_its_reason(tmp_path):
    page, found = _render(_book(tmp_path, lambda ws: _with_data(BubbleChart(), ws, ROWS)))
    assert 'class="sm-chart"' not in page
    assert "bubble chart" in found["drawing.chart"].message


def test_openpyxl_s_deleted_axes_leave_the_plot_its_margins(tmp_path):
    sheet = sheetmosaic.read(_book(tmp_path, lambda ws: _with_data(BarChart(), ws, ROWS)))
    rendered = sheet.layout(mode="excel")
    (draw,) = rendered.charts
    # openpyxl writes its axes deleted: no labels, the plot at the 7-point margins
    assert not any(t.text in ("0", "100") for t in draw.text)
    assert any(t.text == "North" for t in draw.text)


def _notices(path, ref=None):
    sheet = sheetmosaic.read(path, ref=ref)
    return {n.code: n for n in sheet.layout("excel").notices}


def test_a_chart_past_the_range_is_reported_outside_or_cut(tmp_path):
    path = _book(tmp_path, lambda ws: _with_data(BarChart(), ws, ROWS))
    assert "chart.outside" in _notices(path, "A1:A2")
    assert "chart.cut" in _notices(path, "A1:C3")


def test_excel_s_own_markers_are_reported_as_an_approximate_look(tmp_path):
    def make(ws):
        chart = _with_data(LineChart(), ws, ROWS)
        for series in chart.series:
            series.marker.symbol = "auto"
        return chart

    found = _notices(_book(tmp_path, make))
    assert "markers" in found["chart.look"].message


def test_a_fixed_bound_with_the_other_automatic_is_reported(tmp_path):
    def make(ws):
        chart = _with_data(BarChart(), ws, ROWS)
        chart.y_axis.scaling.min = 10
        return chart

    assert "chart.scale" in _notices(_book(tmp_path, make))


def test_skipped_category_labels_are_reported(tmp_path):
    rows = [["", "Values"]] + [[f"Category {k}", k] for k in range(1, 60)]

    def make(ws):
        chart = _with_data(BarChart(), ws, rows)
        chart.x_axis.delete = False
        chart.width, chart.height = 6, 5
        return chart

    assert "chart.labels" in _notices(_book(tmp_path, make, rows))


def test_a_chart_style_s_own_palette_is_reported(tmp_path):
    def make(ws):
        chart = _with_data(BarChart(), ws, ROWS)
        chart.style = 5  # a monochrome style: its shades of one accent are not drawn
        return chart

    assert "style 5" in _notices(_book(tmp_path, make))["chart.look"].message
    plain = _notices(_book(tmp_path, lambda ws: _with_data(BarChart(), ws, ROWS)))
    assert "chart.look" not in plain


def test_chart_text_of_several_lines_is_measured_by_its_widest_line():
    font = rules.Font("Aptos Narrow", 9.0)
    assert rules.width("North\nSouth America", font, "windows") == rules.width(
        "South America", font, "windows"
    )
    assert rules.width("a\tb", font, "windows") == rules.width("a b", font, "windows")


def test_a_plot_placed_by_hand_takes_the_frames_fractions(tmp_path):
    from openpyxl.chart.layout import Layout, ManualLayout

    def make(ws):
        chart = _with_data(BarChart(), ws, ROWS)
        chart.width, chart.height = 12.7, 7.62  # cm: 360 by 216 points
        placed = ManualLayout(layoutTarget="inner", xMode="edge", yMode="edge", x=0.1, y=0.2,
                              w=0.6, h=0.5)  # fmt: skip
        chart.layout = Layout(placed)
        return chart

    (draw,) = sheetmosaic.read(_book(tmp_path, make)).layout("excel").charts
    left, top, width, height = draw._layout["plot"]
    assert (left, top) == pytest.approx((0.1 * 360 - 4, 0.2 * 216 - 4), abs=0.05)
    assert (width, height) == pytest.approx((0.6 * 360, 0.5 * 216), abs=0.05)


def test_a_plot_placed_by_offsets_is_reported_not_drawn(tmp_path):
    from openpyxl.chart.layout import Layout, ManualLayout

    def make(ws):
        chart = _with_data(BarChart(), ws, ROWS)
        chart.layout = Layout(ManualLayout(xMode="factor", yMode="factor", x=0.05, y=0))
        return chart

    (chart,) = sheetmosaic.read(_book(tmp_path, make)).charts
    assert chart.reason == "manual layout of the plot area by offsets"


def test_a_radar_chart_s_value_labels_alone_are_reported(tmp_path):
    def make(ws):
        chart = _with_data(RadarChart(), ws, ROWS)
        chart.x_axis.delete = True  # no category labels, value labels still approximate
        chart.y_axis.delete = False  # openpyxl writes its axes deleted
        return chart

    _, found = _render(_book(tmp_path, make))
    assert "chart.labels" in found


GRID_KINDS = {"column": BarChart, "bar": BarChart, "line": LineChart, "area": AreaChart,
              "stock": StockChart, "radar": RadarChart, "scatter": ScatterChart}  # fmt: skip


@pytest.mark.parametrize("kind", GRID_KINDS)
@pytest.mark.parametrize("axis", ["x_axis", "y_axis"])
@pytest.mark.parametrize("which", ["majorGridlines", "minorGridlines"])
def test_no_gridline_is_lost_without_a_notice(tmp_path, kind, axis, which):
    """A chart's page draws more lines with the gridlines than without, or reports them."""
    from openpyxl.chart.axis import ChartLines

    def book(folder, lines):
        def make(ws):
            chart = GRID_KINDS[kind]()
            if kind == "bar":
                chart.type = "bar"
            chart.x_axis.majorGridlines = chart.y_axis.majorGridlines = None
            chart.x_axis.delete = chart.y_axis.delete = False
            setattr(getattr(chart, axis), which, ChartLines() if lines else None)
            if kind == "scatter":
                xs = Reference(ws, min_col=2, min_row=2, max_row=4)
                chart.series.append(Series(Reference(ws, min_col=3, min_row=2, max_row=4), xs))
                return chart
            return _with_data(chart, ws, STOCK)

        folder.mkdir()
        return _book(folder, make, STOCK)

    plain, _ = _render(book(tmp_path / "plain", False))
    page, found = _render(book(tmp_path / "lined", True))
    assert "drawing.chart" not in found
    reported = "gridlines not drawn" in str(found.get("chart.look"))
    assert reported or page.count("<path") > plain.count("<path")


@pytest.mark.parametrize("axis", ["x_axis", "y_axis"])
def test_minor_tick_marks_are_reported(tmp_path, axis):
    def make(ws):
        chart = _with_data(BarChart(), ws, ROWS)
        chart.x_axis.delete = chart.y_axis.delete = False
        getattr(chart, axis).minorTickMark = "out"
        return chart

    _, found = _render(_book(tmp_path, make))
    assert "tick marks not drawn" in str(found["chart.look"])
