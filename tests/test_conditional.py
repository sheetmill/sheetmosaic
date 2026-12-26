"""Conditional formats: the rules a sheet holds, and what they draw (``ARCHITECTURE.md`` §4.21)."""

import datetime as dt
import math

import pytest
import xlformat
import xlrecalc

import sheetmosaic
from sheetmosaic import _cf_period
from sheetmosaic._pass_conditional import _resolver
from sheetmosaic._read_conditional import NOT_COMPUTED, areas

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.formatting.rule import (  # noqa: E402
    CellIsRule,
    ColorScale,
    ColorScaleRule,
    FormatObject,
    FormulaRule,
    Rule,
)
from openpyxl.styles import Alignment, Color, Font, PatternFill  # noqa: E402
from openpyxl.styles.differential import DifferentialStyle  # noqa: E402
from openpyxl.styles.numbers import NumberFormat  # noqa: E402

from tests.workbooks import save  # noqa: E402

RED = PatternFill(bgColor="FFFF0000")


def _book(tmp_path, build):
    wb = openpyxl.Workbook()
    build(wb.active)
    return save(wb, tmp_path / "cf.xlsx")


def test_the_rules_are_read_by_priority_with_their_formats(tmp_path):
    def build(ws):
        for row in range(1, 6):
            ws.cell(row, 1, row)
        ws["C9"] = 0  # the used range reaches the expression rule's
        ws.conditional_formatting.add(
            "A1:A5", CellIsRule(operator="greaterThan", formula=["3"], fill=RED, font=Font(b=True))
        )
        ws.conditional_formatting.add("C1:C9", FormulaRule(formula=["$A1=2"], stopIfTrue=True))
        ws.conditional_formatting.add(
            "A1:A5",
            Rule(type="top10", dxf=DifferentialStyle(fill=RED)),  # no rank: not computed,
        )

    sheet = sheetmosaic.read(_book(tmp_path, build), platform="mac")
    rules = sheet.conditional_formats
    assert [r.priority for r in rules] == sorted(r.priority for r in rules)
    by_type = {r.type: r for r in rules}
    cell_is = by_type["cellIs"]
    assert (cell_is.operator, cell_is.formulas) == ("greaterThan", ("3",))
    assert cell_is.format.bold is True
    assert cell_is.format.fill.color == "FF0000"
    assert cell_is.status == "shown"
    expression = by_type["expression"]
    assert expression.ranges == (sheetmosaic.CellRange(1, 3, 9, 3),)
    assert expression.stop_if_true
    assert expression.formulas == ("$A1=2",)
    assert by_type["top10"].status == NOT_COMPUTED
    assert expression.applies_to(9, 3)
    assert not expression.applies_to(1, 1)


def test_a_rule_format_reads_its_font_size_and_position(tmp_path):
    def build(ws):
        ws["A1"] = 1
        font = Font(sz=20, vertAlign="superscript")
        ws.conditional_formatting.add("A1", FormulaRule(formula=["TRUE"], font=font))

    sheet = sheetmosaic.read(_book(tmp_path, build), platform="mac")
    found = sheet.conditional_formats[0].format
    assert (found.size, found.vert_align, found.bold) == (20.0, "superscript", None)


def test_rules_outside_the_range_read_are_left_out(tmp_path):
    def build(ws):
        ws["A1"] = 1
        ws["Z99"] = 1
        ws.conditional_formatting.add("Z90:Z99", CellIsRule(operator="equal", formula=["1"]))

    path = _book(tmp_path, build)
    assert sheetmosaic.read(path, ref="A1:B2").conditional_formats == ()
    assert len(sheetmosaic.read(path).conditional_formats) == 1


@pytest.mark.parametrize(
    ("sqref", "found"),
    [
        ("A1", ((1, 1, 1, 1),)),
        ("$B$2:C5 E1", ((2, 2, 5, 3), (1, 5, 1, 5))),
        ("C:D", ((1, 3, 1_048_576, 4),)),
        ("2:3", ((2, 1, 3, 16_384),)),
        ("C5:A1", ((1, 1, 5, 3),)),
        ("A0", None),
        ("XFE1", None),
        ("", None),
    ],
)
def test_a_range_list_reads_as_its_areas(sqref, found):
    got = areas(sqref)
    expected = None if found is None else tuple(sheetmosaic.CellRange(*f) for f in found)
    assert got == expected


def _shown(path, ref=None):
    rendered = sheetmosaic.read(path, platform="mac", ref=ref).layout("excel")
    return rendered, lambda r, c: rendered.cell(r, c).display_style


def _codes(rendered):
    return {n.code for n in rendered.notices}


def test_a_true_cell_is_rule_draws_its_format(tmp_path):
    def build(ws):
        for row in range(1, 5):
            ws.cell(row, 1, row)
        ws.conditional_formatting.add(
            "A1:A4", CellIsRule(operator="greaterThan", formula=["2"], fill=RED, font=Font(b=True))
        )

    _, style = _shown(_book(tmp_path, build))
    assert [style(r, 1).fill for r in range(1, 5)] == [None, None, "FF0000", "FF0000"]
    assert [style(r, 1).font.bold for r in range(1, 5)] == [False, False, True, True]


def test_properties_combine_by_priority_and_stop_if_true_stops(tmp_path):
    def build(ws):
        for row in range(1, 3):
            ws.cell(row, 1, row)
        ws.conditional_formatting.add("A1:A2", FormulaRule(formula=["TRUE"], font=Font(b=True)))
        ws.conditional_formatting.add(
            "A1:A2", FormulaRule(formula=["$A1=1"], fill=RED, font=Font(b=False), stopIfTrue=True)
        )
        ws.conditional_formatting.add("A1:A2", FormulaRule(formula=["TRUE"], font=Font(i=True)))

    _, style = _shown(_book(tmp_path, build))
    # A1: p1 bold, p2 fill (its bold=False loses to p1), stop: p3's italic not drawn
    assert (style(1, 1).font.bold, style(1, 1).fill, style(1, 1).font.italic) == (
        True, "FF0000", False,
    )  # fmt: skip
    # A2: p2 is false, so p3's italic is drawn beside p1's bold
    assert (style(2, 1).font.bold, style(2, 1).fill, style(2, 1).font.italic) == (
        True, None, True,
    )  # fmt: skip


def test_a_rule_not_computed_holds_back_what_its_format_sets(tmp_path):
    def build(ws):
        ws["A1"] = 1
        # the machine's folder, which xlrecalc reports instead of computing
        uncomputed = FormulaRule(formula=['INFO("directory")="x"'], fill=RED)
        ws.conditional_formatting.add("A1", uncomputed)
        ws.conditional_formatting.add(
            "A1",
            FormulaRule(formula=["TRUE"], fill=PatternFill(bgColor="FF00FF00"), font=Font(b=True)),
        )

    rendered, style = _shown(_book(tmp_path, build))
    assert (style(1, 1).fill, style(1, 1).font.bold) == (None, True)
    assert {"cf.formula", "cf.suppressed"} <= _codes(rendered)


def test_a_reference_past_the_range_read_is_not_guessed(tmp_path):
    def build(ws):
        ws["A1"] = 1
        ws["C5"] = 7
        ws.conditional_formatting.add("A1", FormulaRule(formula=["$C$5=7"], fill=RED))

    path = _book(tmp_path, build)
    _, whole = _shown(path)
    assert whole(1, 1).fill == "FF0000"
    rendered, part = _shown(path, ref="A1:B2")
    assert part(1, 1).fill is None
    assert "cf.formula" in _codes(rendered)


def test_every_type_is_computed_and_a_rule_that_cannot_be_is_reported(tmp_path):
    def build(ws):
        ws["A1"] = 1
        ws.conditional_formatting.add("A1", CellIsRule(operator="equal", formula=["1"], fill=RED))
        ws.conditional_formatting.add(
            "A1",
            Rule(type="top10", dxf=DifferentialStyle(fill=RED)),  # no rank: not computed,
        )

    sheet = sheetmosaic.read(_book(tmp_path, build), platform="mac")
    assert [n.code for n in sheet.notices if n.code == "cf"] == []  # every type is computed
    laid = sheet.layout("excel").notices
    assert [n.count for n in laid if n.code == "cf.formula"] == [1]  # the rule without a rank


def test_a_whole_column_reads_as_the_range_read_then_blank(tmp_path):
    def build(ws):
        for row, value in enumerate((1, 1, 2), start=1):
            ws.cell(row, 1, value)
        ws["B1"] = "x"
        ws.conditional_formatting.add(
            "A1:A3", FormulaRule(formula=["COUNTIF($A:$A,A1)>1"], fill=RED)
        )
        ws.conditional_formatting.add(
            "B1", FormulaRule(formula=["COUNTBLANK($A:$A)=1048573"], font=Font(b=True))
        )

    path = _book(tmp_path, build)
    _, style = _shown(path)
    assert [style(r, 1).fill for r in range(1, 4)] == ["FF0000", "FF0000", None]
    assert style(1, 2).font.bold
    sheet = sheetmosaic.read(path, platform="mac")
    resolve = _resolver(sheet)
    column = xlrecalc.Reference(None, 1, 1, 1_048_576, 1)
    box = resolve(column)
    assert box == ((1,), (1,), (2,))  # the rows past the range read are blank: left out
    assert resolve(column) is box  # read once for the pass
    assert resolve(xlrecalc.Reference(None, 5, 1, 1_048_576, 1)) is None


def test_a_rule_number_format_and_alignment_change_the_text_in_every_output(tmp_path):
    def build(ws):
        ws["A1"], ws["A2"] = 0.5, 0.25
        dxf = DifferentialStyle(
            numFmt=NumberFormat(numFmtId=170, formatCode="0.00%"),
            alignment=Alignment(horizontal="left"),
        )
        ws.conditional_formatting.add(
            "A1:A2", Rule(type="expression", dxf=dxf, formula=["$A1>0.3"])
        )

    path = _book(tmp_path, build)
    rendered = sheetmosaic.read(path, platform="mac").layout("excel")
    assert [(rendered.cell(r, 1).text, rendered.cell(r, 1).align) for r in (1, 2)] == [
        ("50.00%", "left"),
        ("0.25", "right"),
    ]
    for fmt in ("text", "markdown", "csv", "html"):
        out = sheetmosaic.render(path, fmt, platform="mac", on_notice="ignore")
        assert ("50.00%" in out, "0.25" in out, "25.00%" in out) == (True, True, False), fmt


SUNDAY = dt.date(2026, 11, 29)
"""A Sunday, the first day of its week."""


def _serial(day):
    return (day - dt.date(1899, 12, 30)).days


@pytest.mark.parametrize(
    ("period", "offsets"),
    [
        ("today", {0}),
        ("yesterday", {-1}),
        ("tomorrow", {1}),
        ("last7Days", {-6, -5, -4, -3, -2, -1, 0}),
        ("thisWeek", {0, 1, 2, 3, 4, 5, 6}),
        ("lastWeek", {-7, -6, -5, -4, -3, -2, -1}),
        ("nextWeek", {7, 8, 9, 10, 11, 12, 13}),
        ("thisMonth", set(range(-28, 2))),
        ("lastMonth", set(range(-59, -28))),
        ("nextMonth", set(range(2, 33))),
    ],
)
def test_a_time_period_is_measured_from_today_in_sunday_weeks(period, offsets):
    found = {
        k for k in range(-70, 70) if _cf_period.applies(period, _serial(SUNDAY) + k + 0.75, SUNDAY)
    }
    assert found == offsets


def test_only_a_number_in_the_calendar_is_a_date_for_a_time_period():
    day = _serial(SUNDAY)
    odd = (1e300, -1e300, -1, 2_958_466, math.inf, -math.inf, math.nan, True, "46355", None)
    assert [_cf_period.applies("today", v, SUNDAY) for v in odd] == [False] * len(odd)
    assert _cf_period.applies("today", day, SUNDAY)
    assert _cf_period.applies("today", day - 1462, SUNDAY, date1904=True)
    assert not _cf_period.applies("today", day, SUNDAY, date1904=True)


def test_a_time_period_rule_draws_where_its_period_holds(tmp_path, monkeypatch):
    monkeypatch.setattr(_cf_period, "today", lambda: SUNDAY)

    def build(ws):
        for column, value in enumerate((_serial(SUNDAY), _serial(SUNDAY) - 1, "x"), start=1):
            ws.cell(1, column, value)
        rule = Rule(type="timePeriod", timePeriod="today", dxf=DifferentialStyle(fill=RED))
        rule.formula = ["FALSE"]  # the period decides, not the formula
        ws.conditional_formatting.add("A1:C1", rule)

    rendered, style = _shown(_book(tmp_path, build))
    assert [style(1, c).fill for c in (1, 2, 3)] == ["FF0000", None, None]
    assert "cf" not in _codes(rendered)


def test_a_color_scale_takes_only_finite_numbers_and_never_fails_on_extremes(tmp_path):
    def build(ws):
        for column, value in enumerate((1e308, -1e308, 0, "x", True), start=1):
            ws.cell(1, column, value)
        ws.conditional_formatting.add(
            "A1:E1",
            ColorScaleRule(
                start_type="min", start_color="FF0000", end_type="max", end_color="0000FF"
            ),
        )

    _, style = _shown(_book(tmp_path, build))
    assert [style(1, c).fill for c in range(1, 6)] == ["0000FF", "FF0000", "0000FF", None, None]


def test_a_color_scale_stop_that_is_no_number_is_not_computed(tmp_path):
    def build(ws):
        ws["A1"], ws["B1"], ws["C1"] = 1, 2, "x"
        ws.conditional_formatting.add(
            "A1:B1",
            Rule(
                type="colorScale",
                colorScale=ColorScale(
                    cfvo=[FormatObject(type="num", val="$C$1"), FormatObject(type="max")],
                    color=[Color(rgb="FFFF0000"), Color(rgb="FF0000FF")],
                ),
            ),
        )

    rendered, style = _shown(_book(tmp_path, build))
    assert (style(1, 1).fill, style(1, 2).fill) == (None, None)
    assert "cf.formula" in _codes(rendered)


def test_a_scale_measures_finite_numbers_only():
    from sheetmosaic import _cf_scale

    assert _cf_scale.numbers([math.inf, -math.inf, math.nan, True, "1", None, 2, 0.5]) == [2, 0.5]


def test_a_bar_length_past_0_or_100_percent_is_held_there():
    from sheetmosaic import _cf_scale

    assert _cf_scale.bar_length(5, [0, 10], -50, 300) == 0.5
    assert _cf_scale.bar_length(10, [0, 10], 10, 1000) == 1.0
    assert _cf_scale.bar_length(7, [7, 7], 10, 90) == 0.5  # equal stops: half way


def test_an_icon_between_captured_sizes_is_interpolated_and_past_them_scaled():
    from sheetmosaic._conditional_model import icon_box, icon_size

    assert icon_size(11, "mac") == (1, 11.5, 1.5)
    assert icon_size(13, "mac") == (1, 13.0, 1.5)  # halfway from 12 (11.5) to 14 (14.5)
    assert icon_size(96, "mac") == (12, 94, 2)  # twice 48's left and side
    assert icon_size(3, "windows") == (0.375, 3.375, 2.25)  # half 6's
    assert icon_size(11, "linux") == icon_size(11, "windows")
    # a 20 pt row: one unit of gridline, then the room
    assert icon_box(11, "bottom", 20, "mac") == (2, 20 - 1.5 - 11.5, 11.5)
    assert icon_box(11, "top", 20, "mac") == (2, 2, 11.5)
    assert icon_box(11, "center", 20, "mac") == (2, 1 + (19 - 11.5) / 2, 11.5)


def _icons_and_bars(ws, *, bar=True):
    from openpyxl.formatting.rule import DataBar, IconSet

    for row, value in enumerate((1, 5, 10), start=1):
        ws.cell(row, 1, value)
    stops = [FormatObject(type="percent", val=v) for v in ("0", "33", "67")]
    ws.conditional_formatting.add(
        "A1:A3", Rule(type="iconSet", iconSet=IconSet(iconSet="3Arrows", cfvo=stops))
    )
    if bar:
        ends = [FormatObject(type="min"), FormatObject(type="max")]
        ws.conditional_formatting.add(
            "A1:A3", Rule(type="dataBar", dataBar=DataBar(cfvo=ends, color="FF638EC6"))
        )


def test_html_draws_an_icon_over_the_data_bar(tmp_path):
    import re
    from urllib.parse import unquote

    from sheetmosaic._conditional_model import icon_box

    sheet = sheetmosaic.read(_book(tmp_path, _icons_and_bars), platform="mac")
    html = sheetmosaic.render(sheet, "html")
    styles = re.findall(r'<td[^>]*style="([^"]*background-image[^"]*)"', html)
    assert len(styles) == 3
    top = styles[2]  # 10: the up arrow, in Excel for Mac's green, over a full bar
    image = top.split("background-image:")[1].split(";")[0]
    assert image.startswith("url('data:image/svg+xml,")
    assert "linear-gradient(to right,#638EC6" in image.split("'),", 1)[1]  # beneath the icon
    assert "rotate(0 8 8)" in unquote(image)
    assert "44844A" in unquote(image)
    left, y, side = icon_box(11, "bottom", 15, "mac")
    px = side * 4 / 3
    assert top.split("background-size:")[1].startswith(f"{px:g}px {px:g}px,")
    assert top.split("background-position:")[1].startswith(f"{left * 4 / 3:g}px {y * 4 / 3:g}px,")
    from sheetmosaic.backends._support import SHOWN
    from sheetmosaic.backends.html import HTMLBackend
    from sheetmosaic.backends.text import TextBackend

    assert HTMLBackend().support["cf.icon"] == SHOWN
    assert TextBackend().support["cf.icon"] != SHOWN


def test_html_draws_an_icon_alone_and_no_layer_without_artwork(tmp_path):
    from sheetmosaic.backends.html._icons import artwork

    sheet = sheetmosaic.read(_book(tmp_path, lambda ws: _icons_and_bars(ws, bar=False)))
    html = sheetmosaic.render(sheet, "html")
    assert html.count("data:image/svg+xml") == 3
    assert "linear-gradient" not in html
    assert artwork("NoIcons", 0, "mac") is None  # draws nothing
    assert artwork("4Stars", 0, "mac") is None  # no such set
    assert artwork("3Stars", 2, "mac") is not None  # the extension's sets are drawn
    assert artwork("3Arrows", 3, "windows") is None


def test_rich_draws_a_bar_s_share_of_the_characters_and_an_icon_s_character(tmp_path):
    pytest.importorskip("rich")
    from sheetmosaic.backends._support import SHOWN
    from sheetmosaic.backends.rich import RichBackend

    sheet = sheetmosaic.read(_book(tmp_path, _icons_and_bars), platform="windows")
    backend = RichBackend()
    lines = [line.plain for line in backend.lines(sheet.layout("characters"))]
    assert [line[0] for line in lines] == ["↓", "→", "↑"]  # 3Arrows, lowest first

    def barred(line):
        return sum(
            span.end - span.start
            for span in line.spans
            if span.style.bgcolor is not None
            and span.style.bgcolor.triplet.hex.upper() == "#638EC6"
        )

    spans = [barred(line) for line in backend.lines(sheet.layout("characters"))]
    assert spans == [1, 4, 7]  # 10 % to 90 % of 8 characters
    support = backend.support
    assert support["cf.data_bar"] != SHOWN
    assert support["cf.icon"] != SHOWN
    assert support["cf.icon"].outcome == support["cf.data_bar"].outcome == "approximated"


def _retyped(path, old, new):
    """``path`` with its rule's type rewritten in the sheet's XML (openpyxl writes only known
    types)."""
    import zipfile

    from capture import xmlform

    with zipfile.ZipFile(path) as archive:
        items = [(i, archive.read(i.filename)) for i in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                assert text.count(f'type="{old}"') == 1
                data = text.replace(f'type="{old}"', f'type="{new}"').encode("utf-8")
            archive.writestr(info, data)
    return path


def test_cf_reports_a_rule_of_a_type_excel_does_not_know(tmp_path):
    def build(ws):
        ws["A1"] = 1
        ws.conditional_formatting.add("A1", FormulaRule(formula=["TRUE"], fill=RED))

    path = _retyped(_book(tmp_path, build), "expression", "futureRule")
    sheet = sheetmosaic.read(path, platform="mac")
    assert sheet.conditional_formats == ()  # xlio reads it with no type: left out
    found = [n for n in sheet.notices if n.code == "cf"]
    assert [(n.count, dict(n.context)) for n in found] == [(1, {"types": "futureRule"})]


def test_cf_leaves_known_types_to_the_layout_and_extension_rules_it_draws(tmp_path):
    from capture import cf_bars_ext

    def build(ws):
        for row in range(1, 4):
            ws.cell(row, 1, row)
        ws.conditional_formatting.add("A1:A3", Rule(type="top10", rank=1))

    sheet = sheetmosaic.read(_book(tmp_path, build), platform="mac")
    assert [n for n in sheet.notices if n.code == "cf"] == []
    bars = sheetmosaic.read(cf_bars_ext.build(tmp_path / "bars.xlsx") and tmp_path / "bars.xlsx")
    assert [n for n in bars.notices if n.code == "cf"] == []


def _scale_book(tmp_path, end_type, end_value):
    def build(ws):
        ws["A1"] = 100
        for column, value in zip("BCD", (0, 50, 100), strict=True):
            ws[f"{column}5"] = value
        ws.conditional_formatting.add(
            "B5:D5",
            ColorScaleRule(
                start_type="num", start_value=0, start_color="FFFFFFFF",
                end_type=end_type, end_value=end_value, end_color="FF000000",
            ),
        )  # fmt: skip

    return _book(tmp_path, build)


def test_a_stop_formula_is_read_at_a1_from_the_rule_s_corner(tmp_path):
    # "B5" in a rule over B5:D5 reads A1 (xlrecalc's capture cf_cfvo): the end stop is 100, so
    # C5's 50 is half way; read at the corner, B5's 0 would make every number the end color.
    sheet = sheetmosaic.read(_scale_book(tmp_path, "num", "B5"), platform="mac")
    fills = [sheet.layout("excel").cell(5, c).fill for c in (2, 3, 4)]
    assert fills[0] == "FFFFFF"
    assert fills[1] not in ("FFFFFF", "000000")
    assert fills[2] == "000000"


def test_a_percentile_stop_with_an_operator_draws_as_the_lowest_value(tmp_path):
    from sheetmosaic._cf_scale import _operator

    assert _operator("25+25")
    assert _operator("=$A$1/10")
    assert not _operator("$A$5")
    assert not _operator("-5")
    assert not _operator("1E-3")
    assert not _operator('"a-b"')
    import zipfile

    from capture import xmlform

    path = _scale_book(tmp_path, "percentile", 50)
    with zipfile.ZipFile(path) as archive:  # openpyxl takes only a number: the file's formula
        items = [(i, archive.read(i.filename)) for i in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                assert text.count('type="percentile" val="50"') == 1
                data = text.replace('val="50"', 'val="$A$1/2"').encode("utf-8")
            archive.writestr(info, data)
    sheet = sheetmosaic.read(path, platform="mac")
    # both stops at the lowest value (0): every number, 0 included, is at the end, its color;
    # read as the 50th percentile, the end would be 50 and 0 white
    fills = [sheet.layout("excel").cell(5, c).fill for c in (2, 3, 4)]
    assert fills == ["000000", "000000", "000000"]


def _rule(kind):
    from types import SimpleNamespace

    return SimpleNamespace(type=kind)


def test_empty_text_counts_the_blanks_beside_it_as_duplicates():
    from sheetmosaic import _cf_scale

    # capture cf_duplicate_ranges (xlrecalc, both platforms): empty text beside a blank, and two
    # empty texts, are duplicates; a blank is neither
    cells = {(1, 1): "", (2, 1): None, (3, 1): "a", (4, 1): "A", (5, 1): 2.0}
    duplicates = _cf_scale.statistic_marks(_rule("duplicateValues"), cells, "windows")
    unique = _cf_scale.statistic_marks(_rule("uniqueValues"), cells, "windows")
    assert duplicates == {(1, 1), (3, 1), (4, 1)}
    assert unique == {(5, 1)}
    two = {(1, 1): "", (2, 1): ""}
    assert _cf_scale.statistic_marks(_rule("duplicateValues"), two, "mac") == {(1, 1), (2, 1)}
    assert _cf_scale.statistic_marks(_rule("uniqueValues"), {(1, 1): ""}, "mac") == {(1, 1)}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_duplicate_rule_reads_texts_by_the_region_and_the_date_system(tmp_path, platform):
    from openpyxl.formatting.rule import Rule
    from openpyxl.utils.datetime import CALENDAR_MAC_1904

    red = DifferentialStyle(fill=PatternFill(bgColor="FFFF0000"))
    day = 46054  # 2026-02-01, a serial of the 1900 date system

    def marked(region, *, date1904=False):
        wb = openpyxl.Workbook()
        if date1904:
            wb.epoch = CALENDAR_MAC_1904
        columns = ((1.5, "1,5"), (2.5, "2.5"), (day, "2/1/2026"), (day - 1462, "2/1/2026"))
        for k, values in enumerate(columns, 1):
            for row, value in enumerate(values, 1):
                wb.active.cell(row, k, value)
            letter = "ABCD"[k - 1]
            rule = Rule(type="duplicateValues", dxf=red)
            wb.active.conditional_formatting.add(f"{letter}1:{letter}2", rule)
        wb.save(tmp_path / "duplicates.xlsx")
        settings = xlformat.RegionalSettings(region)
        laid = sheetmosaic.read(
            tmp_path / "duplicates.xlsx", platform=platform, regional_settings=settings
        ).layout("excel")
        cells = [c for row in laid.rows for c in row.cells if c.display_style.fill]
        return sorted(c.cell.coordinate for c in cells)

    assert marked("en-US") == ["B1", "B2", "C1", "C2"]
    assert marked("en-US", date1904=True) == ["B1", "B2", "D1", "D2"]
    assert marked("es-ES")[:2] == ["A1", "A2"]
    assert "B1" not in marked("es-ES")
    assert marked("es-MX")[:2] == ["B1", "B2"]


def test_a_duplicate_rule_past_its_wildcard_matches_is_held_back(monkeypatch):
    from sheetmosaic import _cf_scale

    monkeypatch.setattr(_cf_scale, "DUPLICATE_MATCHES", 3)
    cells = {(row, 1): f"a{row}*" for row in range(1, 4)}
    assert _cf_scale.statistic_marks(_rule("duplicateValues"), cells, "windows") is None
    monkeypatch.setattr(_cf_scale, "DUPLICATE_MATCHES", 9)
    assert _cf_scale.statistic_marks(_rule("duplicateValues"), cells, "windows") == set()


def test_a_duplicate_rule_counts_a_large_range_in_linear_time():
    import time

    from sheetmosaic import _cf_scale

    cells = {(row, 1): float(row % 5_000) for row in range(1, 20_001)}
    start = time.perf_counter()
    marks = _cf_scale.statistic_marks(_rule("duplicateValues"), cells, "windows")
    assert marks is not None
    assert len(marks) == 20_000
    assert time.perf_counter() - start < 5  # pairwise, it took minutes
