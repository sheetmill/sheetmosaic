"""Capture what Excel shows of the same workbooks in another region (ARCHITECTURE.md §3.2).

    uv run --group capture python -m capture.regional build FOLDER   # the workbooks, no Excel
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.regional run de
    uv run --group capture python -m capture.regional read de        # the saved capture again

Excel shows a file by the regional settings of the system it runs on. The workbooks here
are read by Excel in the regions of Germany (``de``), Spain (``es``) and Mexico (``mx``) and, as the
control, of the United States (``en``), the display language English in each (:data:`PARTS_OF`: the
parts a region's run reads); ``run`` refuses an Excel in another region than the one named. The
workbooks:

- ``regional_cells.xlsx``, one sheet. Formats (:data:`FORMATS`): a value under a built-in number
  format named by its id alone, under a code the file states, or under a code stated beside a
  built-in id, in column B (40 characters) and again in C (10 characters), D (9) and E (7), where a
  long date or amount is a run of ``#``. Rules (:data:`RULES`): conditional formats that read a
  number as text, a text as a number or a threshold given as text, and the week's periods over the
  29 days round the day of the run; each marks a cell with a red fill or, a color scale, with its
  color.
- ``regional_charts.xlsx``, a chart a sheet (:data:`CHARTS`), as openpyxl writes them: its caches
  empty, so every label comes from the cells and the axis's own format.
- ``regional_window.xlsx``, one window at zoom 100, not in the United States' region
  (:data:`WINDOW`): formatted cells, measured as ``text_style`` measures its groups, beside a chart
  over dates.
- ``regional_objects.xlsx``, one window: a timeline with four months chosen and slicers over dates
  and over amounts with decimals. Its texts are read from the picture by eye, into
  ``regional_objects.tsv``.
- ``regional_texts.xlsx``, one window: conditional formats that compare texts (:data:`TEXT_RULES`)
  over words that a language orders in its own way (:data:`WORDS`: ``ñ``, ``ch``, ``ll``, accents),
  a rule a column. Both what Excel reports as displayed and, on the Mac, what the window draws.
- ``regional_pivots.xlsx``, the objects' workbook opened on its pivot tables' sheet, whose cells'
  texts are read.
- ``regional_axes.xlsx``, one window (Mac): four charts, without caches and with them, for where
  their plots start and end (:data:`AXES`): ``regional_axes_<region>.tsv``.
- the rules that read numbers and texts in a window of their own (Mac), for what the window draws
  beside what Excel's scripting reads: ``regional_rules_<region>.tsv``.

And the ``charts`` suite's own workbooks whose labels hold decimals or dates
(:data:`CHART_FILES`), read again in Germany's region: the same boxes and scales, whose labels'
widths alone differ.

``regional_cells_<region>.tsv`` holds each cell's text and displayed fill,
``regional_charts_<region>.tsv`` and ``charts_de.tsv`` the parts of ``charts.tsv``,
``regional_window_<region>.tsv`` the columns of ``text_style.tsv``. Excel for Windows reads the same
workbooks by the capture jobs ``regional_de``, ``regional_es``, ``regional_mx``, ``regional_en``,
``regional_more_en`` and ``charts_de``
(``capture/job.py``).
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import shutil
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture import charts, cli, text_style
from capture.text_style import Case

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "regional"
CAPTURES = ROOT / "tests" / "captures"
REGIONS = {"de": "de-DE", "en": "en-US", "es": "es-ES", "mx": "es-MX"}
"""Each region a run names, and its tag."""
CELLS, CHARTS_FILE, WINDOW_FILE, OBJECTS_FILE = (
    "regional_cells.xlsx", "regional_charts.xlsx", "regional_window.xlsx", "regional_objects.xlsx",
)  # fmt: skip
CHARTS_SUITE, CHARTS_SOURCE = "regional_charts", "capture/regional.py"
"""What the header of ``regional_charts_<region>.tsv`` names: the suite, and where its cases are."""
TEXTS_FILE, PIVOTS_FILE = "regional_texts.xlsx", "regional_pivots.xlsx"
AXES_FILE = "regional_axes.xlsx"
SHEET = "cells"
RED = "FF0000"
MOMENT = 46082.765  # 2026-03-01 18:21:36
WIDTHS = {"B": 40.0, "C": 10.0, "D": 9.0, "E": 7.0}
"""The columns a value is shown in, and their widths in characters."""

FORMATS: tuple[tuple[str, float | str, int | str, int | None], ...] = (
    *((f"id {i}", v, i, None)
      for i in (0, 2, 3, 4, 6, 7, 8, 10, 11, 12, 37, 38, 39, 40, 41, 43, 44, 48)
      for v in (1234567.891, -1234.5)),
    *((f"id {i}", MOMENT, i, None) for i in (14, 15, 16, 18, 19, 20, 21, 22, 45, 46, 47)),
    ("id 44 zero", 0, 44, None),
    ("General small", 0.000012345, 0, None),
    ("General large", 123456789012.5, 0, None),
    ("beside id 5", -1234.5, '"$"#,##0_);\\("$"#,##0\\)', 5),
    ("beside id 42", 1234.5, '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)', 42),
    ("beside id 17", MOMENT, "yyyy\\-mm", 17),
    *((code, MOMENT, code, None)
      for code in ("m/d/yyyy", "d-mmm-yyyy", "d mmmm yyyy", "dddd, mmmm d, yyyy", "ddd d mmm",
                   "mmmm", "mmmmm", "yyyy-mm-dd", "h:mm AM/PM", "[$-409]d mmmm yyyy",
                   "[$-407]d mmmm yyyy", "[$-F800]dddd, mmmm dd, yyyy", "[$-F400]h:mm:ss AM/PM")),
    *((code, v, code, None)
      for code in ("#,##0.0", "0.00E+00", '#,##0.00 "€"', "[$€-407] #,##0.00", "$#,##0.00",
                   '"$"#,##0.00;[Red]-"$"#,##0.00', "0.0%", "#,##0.0,", "# ?/?")
      for v in (1234567.891, -1234.5)),
    ("text of a number", "1,234.50", 0, None),
    ("text of a date", "3/1/2026", 0, None),
)  # fmt: skip
"""(name, value, a built-in id or a code, the id the code stands beside). A code beside an id is
the whole workbook's, so those three ids are not asked alone."""

NAMED = (
    "m/d/yyyy", "m/d/yy", "d-mmm-yy", "d-mmm", "mmm-yy", "h:mm", "h:mm:ss", "m/d/yyyy h:mm",
    "m/d/yy h:mm",
)  # fmt: skip
"""Codes that are a built-in date's or time's in the United States, stated by a file under an id of
its own."""
AMOUNT_CODES = (
    "#,##0_);(#,##0)", "#,##0.00_);(#,##0.00)", "$#,##0.00_);($#,##0.00)",
    '"$"#,##0.00_);\\("$"#,##0.00\\)', '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
)  # fmt: skip
"""The same of a built-in number's or amount's."""
FORMATS += (
    *((f"own id {code}", MOMENT, f'0"own{k}"', None) for k, code in enumerate(NAMED)),
    *((f"own id {code}", -1234.5, f'0"own{k}"', None)
      for k, code in enumerate(AMOUNT_CODES, len(NAMED))),
)  # fmt: skip
OWN = NAMED + AMOUNT_CODES
"""The codes written in place of the ``own<k>`` ones: openpyxl gives them their built-in id."""

DAYS = tuple(range(-14, 15))
"""Days from the day of the run, for the week's periods."""
TEXTS = (1.5, "1,5", "1.5", 1234.5, 0.5, 46054, "1.2.2026")
"""What the text rules are asked over; 46054 is 1 February 2026."""


@dataclass(frozen=True)
class Rule:
    """One row's conditional format over its values, from column B on."""

    name: str
    values: tuple[Any, ...]
    attributes: tuple[tuple[str, Any], ...]
    formulas: tuple[str, ...] = ()
    stops: tuple[tuple[str, str, str], ...] = ()
    """A color scale's stops: type, value and color."""


def _text(kind: str, text: str, formula: str) -> Rule:
    attributes = (("type", kind), ("operator", kind), ("text", text))
    return Rule(f"{kind} {text}", TEXTS, attributes, (formula,))


def _contains(text: str) -> Rule:
    return _text("containsText", text, f'NOT(ISERROR(SEARCH("{text}",{{c}})))')


def _begins(text: str) -> Rule:
    return _text("beginsWith", text, f'LEFT({{c}},LEN("{text}"))="{text}"')


def _expression(formula: str) -> Rule:
    return Rule(formula, TEXTS, (("type", "expression"),), (formula,))


def _scale(kind: str, low: str, high: str) -> Rule:
    stops = ((kind, low, "FFFFFF"), (kind, high, "0000FF"))
    return Rule(f"scale {kind} {low} {high}", (1, 1.5, 2, 2.5, 3), (("type", "colorScale"),),
                (), stops)  # fmt: skip


RULES: tuple[Rule, ...] = (
    _contains("1,5"),
    _contains("1.5"),
    _begins("0,"),
    _begins("0."),
    Rule('cellIs "1,5"', TEXTS, (("type", "cellIs"), ("operator", "equal")), ('"1,5"',)),
    Rule("cellIs 1.5", TEXTS, (("type", "cellIs"), ("operator", "equal")), ("1.5",)),
    _expression('{c}="1,5"*1'),
    _expression('{c}="1.5"*1'),
    _expression('{c}=DATEVALUE("1.2.2026")'),
    _expression('TEXT({c},"0,0")="1,5"'),
    _expression('{c}&""="1,5"'),
    _scale("num", "1.5", "2.5"),
    _scale("formula", "1.5", "2.5"),
    _scale("formula", 'VALUE("1,5")', 'VALUE("2,5")'),
    _scale("formula", '"1,5"', '"2,5"'),
    *(Rule(period, DAYS, (("type", "timePeriod"), ("timePeriod", period)), (formula,))
      for period, formula in (
          ("thisWeek", "AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,"
                       "ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))"),
          ("lastWeek", "AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),"
                       "TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))"),
          ("nextWeek", "AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),"
                       "ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))"),
      )),
)  # fmt: skip


@dataclass(frozen=True)
class Chart:
    """One chart: its kind, its categories and values and the number formats of each."""

    name: str
    kind: str
    categories: tuple[Any, ...]
    values: tuple[float, ...]
    category_format: str = "General"
    value_format: str = "General"
    axis_format: str | None = None
    """The value axis's own format; ``None``: linked to its cells."""
    category_axis_format: str | None = None
    labels: bool = False
    named: bool = True
    """Whether the series has a name."""


_DAY = dt.date(2026, 2, 20)
_DAYS = tuple(_DAY + dt.timedelta(days=k) for k in range(12))
_MONTHS = tuple(dt.date(2026, m, 1) for m in range(1, 9))
_NAMES = ("North", "South", "East", "West")
_AMOUNTS = (1234.5, 8250.25, 4100.0, 6999.99)
_LINE = (3.5, 4.25, 4.0, 5.5, 6.0, 5.25, 4.75, 6.5, 7.0, 6.25, 5.0, 4.5)
CHARTS: tuple[Chart, ...] = (
    Chart("decimals", "column", _NAMES, (0.25, 0.75, 0.5, 0.9), labels=True),
    Chart("thousands", "column", _NAMES, _AMOUNTS, value_format="#,##0.00", labels=True),
    Chart("thousands_own", "column", _NAMES, _AMOUNTS, axis_format="#,##0.0"),
    Chart("currency_id", "column", _NAMES, _AMOUNTS, value_format='"$"#,##0.00_);("$"#,##0.00)',
          labels=True),
    Chart("currency_stated", "column", _NAMES, _AMOUNTS, value_format='"$"#,##0.00', labels=True),
    Chart("percent", "column", _NAMES, (0.125, 0.5, 0.375, 0.25), value_format="0.0%"),
    Chart("bar_decimals", "bar", _NAMES, (0.0125, 0.0075, 0.005, 0.02), labels=True),
    Chart("bar_large", "bar", _NAMES, (1.5e10, 7.5e9, 5e9, 2e10)),
    Chart("number_categories", "column", (0.5, 1.5, 2.5, 1234.5), (3.0, 5.0, 4.0, 6.0)),
    Chart("short_dates", "line", _DAYS, _LINE, "mm-dd-yy"),
    Chart("short_dates_few", "line", _DAYS[:4], _LINE[:4], "mm-dd-yy"),
    Chart("day_months", "line", _DAYS, _LINE, "d-mmm-yy"),
    Chart("months", "line", _MONTHS, _LINE[:8], "mmmm yyyy"),
    Chart("short_months", "line", _MONTHS, _LINE[:8], "mmm-yy"),
    Chart("weekdays", "line", _DAYS[:7], _LINE[:7], "dddd"),
    Chart("slashes", "line", _DAYS, _LINE, "m/d/yyyy;@"),
    Chart("axis_own", "line", _DAYS, _LINE, "mm-dd-yy", category_axis_format="d mmmm"),
    Chart("unnamed", "column", _NAMES, (0.25, 0.75, 0.5, 0.9), named=False),
    *(Chart(f"amount_own_{k}", "column", _NAMES, _AMOUNTS, axis_format=code)
      for k, code in enumerate(AMOUNT_CODES)),
    *(Chart(f"time_own_{k}", "column", _NAMES, (0.25, 0.375, 0.125, 0.3), axis_format=code)
      for k, code in enumerate(("h:mm", "h:mm:ss", "h:mm AM/PM"))),
    *(Chart(f"date_own_{k}", "line", _DAYS[:6], _LINE[:6], category_axis_format=code)
      for k, code in enumerate(("m/d/yyyy", "m/d/yy", "m/d/yyyy h:mm", "m/d/yy h:mm"))),
)  # fmt: skip

CHART_FILES = re.compile(r"charts_([0-4]|horizontal|dates_\d|dates_(axis|more|held)_\d)\.xlsx")
"""The ``charts`` suite's workbooks read again in Germany's region."""

GROUP = "regional"
WINDOW = (
    ("C4", 1234567.891, "#,##0.00", "right"),
    ("C5", -1234.5, '"$"#,##0.00_);("$"#,##0.00)', "right"),
    ("C6", MOMENT, "mm-dd-yy", "right"),
    ("C7", MOMENT, "d-mmm-yy", "right"),
    ("C8", MOMENT, "dddd, d mmmm yyyy", "left"),
    ("C9", 0.125, "0.0%", "center"),
    ("C10", 1234.5, "General", "right"),
    ("C11", MOMENT, "[$-F800]dddd, mmmm dd, yyyy", "left"),
    ("E4", MOMENT, "mm-dd-yy", "right"),
    ("E5", 1234567.891, "#,##0.00", "right"),
    ("E6", MOMENT, "m/d/yy h:mm", "right"),
    ("E7", 1.5, "General", "right"),
)
"""The window's cells: C is 30 characters wide, E 8."""


# Building -------------------------------------------------------------------------------------


def row_of(rule: Rule) -> int:
    return len(FORMATS) + 4 + RULES.index(rule)


def cells() -> list[tuple[str, str, str]]:
    """(kind, case, cell) for every cell read, in the sheet's order."""
    from openpyxl.utils import get_column_letter

    out = [
        ("format", f"{name} {value!r}", f"{column}{row}")
        for row, (name, value, _, _) in enumerate(FORMATS, 2)
        for column in WIDTHS
    ]
    out += [
        ("rule", f"{rule.name} {value!r}", f"{get_column_letter(2 + k)}{row_of(rule)}")
        for rule in RULES
        for k, value in enumerate(rule.values)
    ]
    return out


def _cells_workbook(path: Path) -> None:
    import openpyxl
    from openpyxl.formatting import rule as rules
    from openpyxl.styles import PatternFill, numbers
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    for column, width in WIDTHS.items():
        ws.column_dimensions[column].width = width
    besides: dict[str, int] = {}
    for row, (name, value, code, beside) in enumerate(FORMATS, 2):
        ws.cell(row, 1, name)
        for column in range(2, 2 + len(WIDTHS)):
            cell = ws.cell(row, column, value)
            if isinstance(code, str):
                cell.number_format = code
                if beside is not None:
                    besides[code] = beside
            elif code:
                cell.number_format = numbers.BUILTIN_FORMATS.get(code) or f"__id{code}__"
    red = DifferentialStyle(fill=PatternFill(bgColor="FF" + RED))
    for rule in RULES:
        row = row_of(rule)
        ws.cell(row, 1, rule.name)
        for k, value in enumerate(rule.values):
            cell = ws.cell(row, 2 + k)
            if rule.values is DAYS:
                cell.value = f"=TODAY(){value:+d}"
            else:
                cell.value = value
        area = f"B{row}:{get_column_letter(1 + len(rule.values))}{row}"
        if rule.stops:
            (k1, v1, c1), (k2, v2, c2) = rule.stops
            made = rules.ColorScaleRule(
                start_type=k1, start_value=v1, start_color="FF" + c1,
                end_type=k2, end_value=v2, end_color="FF" + c2,
            )  # fmt: skip
        else:
            formulas = [f.replace("{c}", f"B{row}") for f in rule.formulas]
            made = rules.Rule(dxf=red, formula=formulas, **dict(rule.attributes))
        ws.conditional_formatting.add(area, made)
    wb.save(path)
    _beside_ids(path, besides)


def _beside_ids(path: Path, besides: dict[str, int]) -> None:
    """Each code of ``besides`` written beside its built-in id, as Excel saves such a format."""
    from xml.sax.saxutils import quoteattr

    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == "xl/styles.xml":
                text = data.decode("utf-8")
                for k, code in enumerate(OWN):
                    placeholder = f"0&quot;own{k}&quot;"
                    assert text.count(placeholder) == 1, placeholder
                    text = text.replace(placeholder, quoteattr(code, {'"': "&quot;"})[1:-1])
                for found in re.findall(r"<numFmt [^>]*>", text):
                    number = re.search(r'numFmtId="(\d+)"', found)
                    assert number is not None
                    for code, beside in besides.items():
                        if quoteattr(code)[1:-1] in found or code.replace('"', "&quot;") in found:
                            text = text.replace(f'numFmtId="{number[1]}"', f'numFmtId="{beside}"')
                data = text.encode("utf-8")
            z.writestr(info, data)


def _add_chart(ws: Any, chart: Chart, at: str, first: int = 1, column: int = 1) -> None:
    """The chart's table with its corner at row ``first``, column ``column``, and the chart."""
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.chart.label import DataLabelList

    ws.cell(first, column, "label")
    if chart.named:
        ws.cell(first, column + 1, "share")
    for k, (name, value) in enumerate(zip(chart.categories, chart.values, strict=True), first + 1):
        ws.cell(k, column, name).number_format = chart.category_format
        ws.cell(k, column + 1, value).number_format = chart.value_format
    last = first + len(chart.values)
    made: Any = LineChart() if chart.kind == "line" else BarChart()
    if chart.kind == "bar":
        made.type = "bar"
    top = first if chart.named else first + 1
    made.add_data(Reference(ws, min_col=column + 1, min_row=top, max_row=last),
                  titles_from_data=chart.named)  # fmt: skip
    made.set_categories(Reference(ws, min_col=column, min_row=first + 1, max_row=last))
    made.x_axis.delete = made.y_axis.delete = False
    for axis, own in ((made.x_axis, chart.category_axis_format), (made.y_axis, chart.axis_format)):
        axis.number_format = own or "General"
        axis.numFmt.sourceLinked = own is None
    if chart.labels:
        made.dataLabels = DataLabelList(showVal=True, showSerName=False, showCatName=False,
                                        showLegendKey=False, showPercent=False)  # fmt: skip
    ws.add_chart(made, at)


def _charts_workbook(path: Path) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    for k, chart in enumerate(CHARTS):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = f"c{k}"
        _add_chart(ws, chart, "E2")
    wb.save(path)


AXES = tuple(c for c in CHARTS if c.name in ("percent", "currency_stated", "months", "time_own_2"))
"""Charts whose labels' widths alone do not say what a region makes of their codes."""
AXES_MARKERS = ("A1", "AN40")


def _axes_workbook(path: Path) -> None:
    """``AXES`` on one sheet, without caches in the first row, with them in the second, as a
    workbook saved by Excel has them; their tables below."""
    import openpyxl
    from openpyxl.chart.data_source import NumData, NumVal
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.datetime import to_excel

    def stored(code: str, values: Any) -> Any:
        points = [NumVal(idx=k, v=repr(float(v))) for k, v in enumerate(values)]
        return NumData(formatCode=code, ptCount=len(points), pt=points)

    wb = openpyxl.Workbook()
    ws = wb.active
    for marker in AXES_MARKERS:
        ws[marker].fill = PatternFill("solid", fgColor="FFFF00FF")
    for k, chart in enumerate(AXES):
        for row, cached in ((3, False), (21, True)):
            at = f"{get_column_letter(2 + 9 * k)}{row}"
            _add_chart(ws, chart, at, 60 + row, 2 + 9 * k)
            if cached:
                (series,) = ws._charts[-1].series
                series.val.numRef.numCache = stored(chart.value_format, chart.values)
                if chart.kind == "line":
                    days = [to_excel(day) for day in chart.categories]
                    series.cat.numRef.numCache = stored(chart.category_format, days)
    wb.save(path)


def fill(ws: Any) -> list[Case]:
    """The window's cells and chart; the cells as ``text_style`` cases."""
    from openpyxl.styles import Alignment, Font

    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["E"].width = 8
    for name, value, code, side in WINDOW:
        cell = ws[name]
        cell.value, cell.number_format = value, code
        cell.font = Font(name="Aptos Narrow", size=11)
        cell.alignment = Alignment(horizontal=side)
    chart = next(c for c in CHARTS if c.name == "short_dates_few")
    _add_chart(ws, chart, "L3", 24, 12)
    return [Case(GROUP, f"{code} {side}", name, ("ink",)) for name, _, code, side in WINDOW]


text_style.FILLS[GROUP] = fill
text_style.ZOOMS[GROUP] = (100,)


DRAWN_RULES = tuple(rule for rule in RULES if rule.values is TEXTS)
"""The rules that read numbers and texts, drawn in a window of their own."""


def rule_cell(row: int, column: int) -> str:
    """The cell of ``DRAWN_RULES[row]`` over ``TEXTS[column]`` in the window of rules."""
    return f"{'CDEFGHI'[column]}{4 + row}"


def fill_rules(ws: Any) -> None:
    """The rules' window: a rule a row over ``TEXTS``, columns C to I."""
    from openpyxl.formatting.rule import Rule as Made
    from openpyxl.styles import PatternFill
    from openpyxl.styles.differential import DifferentialStyle

    red = DifferentialStyle(fill=PatternFill(bgColor="FF" + RED))
    for r, rule in enumerate(DRAWN_RULES):
        for c, value in enumerate(TEXTS):
            ws[rule_cell(r, c)] = value
        first = rule_cell(r, 0)
        formulas = [f.replace("{c}", first) for f in rule.formulas]
        area = f"{first}:{rule_cell(r, len(TEXTS) - 1)}"
        made = Made(dxf=red, formula=formulas, **dict(rule.attributes))
        ws.conditional_formatting.add(area, made)


WORDS = (
    "n", "N", "na", "nz", "ñ", "Ñ", "ña", "o", "c", "cz", "ch",
    "Ch", "d", "l", "lz", "ll", "m", "a", "á", "u", "ü",
)  # fmt: skip
"""What the text rules compare, a word a row from row 4."""
TEXT_RULES: tuple[Rule, ...] = (
    *(Rule(f"{operator} {' '.join(texts)}", WORDS, (("type", "cellIs"), ("operator", operator)),
           tuple(f'"{t}"' for t in texts))
      for operator, *texts in (
          ("greaterThan", "n"), ("greaterThan", "nz"), ("greaterThan", "ñ"), ("lessThan", "o"),
          ("between", "c", "cz"), ("between", "l", "lz"), ("equal", "ñ"), ("equal", "a"),
      )),
    Rule('{c}>"cz"', WORDS, (("type", "expression"),), ('{c}>"cz"',)),
    Rule('{c}="u"', WORDS, (("type", "expression"),), ('{c}="u"',)),
    _contains("n"),
    _begins("c"),
    Rule("duplicateValues", WORDS, (("type", "duplicateValues"),)),
)  # fmt: skip
"""Rules that compare or search texts, a rule a column from column C."""
TEXT_MARKERS = ("B2", "Q26")


def text_cell(rule: int, word: int) -> str:
    """The cell of ``TEXT_RULES[rule]`` over ``WORDS[word]``."""
    return f"{'CDEFGHIJKLMNO'[rule]}{4 + word}"


def text_cells() -> list[tuple[str, str]]:
    """(case, cell) for every cell of the texts' sheet, a rule after another."""
    return [
        (f"{rule.name} {word}", text_cell(r, w))
        for r, rule in enumerate(TEXT_RULES)
        for w, word in enumerate(WORDS)
    ]


def fill_texts(ws: Any) -> None:
    """The texts' sheet: the words again under each rule."""
    from openpyxl.formatting.rule import Rule as Made
    from openpyxl.styles import PatternFill
    from openpyxl.styles.differential import DifferentialStyle

    red = DifferentialStyle(fill=PatternFill(bgColor="FF" + RED))
    for r, rule in enumerate(TEXT_RULES):
        for w, word in enumerate(WORDS):
            ws[text_cell(r, w)] = word
        first = text_cell(r, 0)
        formulas = [f.replace("{c}", first) for f in rule.formulas]
        made = Made(dxf=red, formula=formulas, **dict(rule.attributes))
        ws.conditional_formatting.add(f"{first}:{text_cell(r, len(WORDS) - 1)}", made)


PIVOT_AREA = "A1:H8"
"""The pivot tables' cells, all three."""


def _pivots_workbook(source: Path, path: Path) -> None:
    """``source`` (the objects' workbook) opened on its last sheet, the pivot tables'."""
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            data = old.read(info.filename)
            if info.filename == "xl/workbook.xml":
                data, n = re.subn(rb'( activeTab="\d+")', b"", data)
                data, n = re.subn(rb"<workbookView", b'<workbookView activeTab="2"', data, count=1)
                if n != 1:
                    raise ValueError("no workbook view to open on the pivot tables")
            elif re.fullmatch(r"xl/worksheets/sheet\d+\.xml", info.filename):
                data = re.sub(rb' tabSelected="\w+"', b"", data)
            new.writestr(info, data)


def _pivots_first(source: Path, path: Path) -> None:
    """``source`` with the pivot tables' sheet first: the one the Mac's reads are of."""
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            data = old.read(info.filename)
            if info.filename == "xl/workbook.xml":
                (sheet,) = re.findall(rb'<sheet name="Pivots"[^>]*/>', data)
                data = data.replace(sheet, b"").replace(b"<sheets>", b"<sheets>" + sheet)
                data = data.replace(b' activeTab="2"', b' activeTab="0"')
            new.writestr(info, data)


OBJECT_BOXES = {"timeline": (20.0, 20.0, 262.5, 108.0), "amounts": (300.0, 20.0, 144.0, 180.0),
                "dates": (460.0, 20.0, 144.0, 180.0)}  # fmt: skip
"""The timeline and the two slicers, by name: left, top, width and height in points."""
OBJECT_MARKERS = ("B20", "P24")
SOLD = tuple((dt.datetime(2025, 3, 2) + dt.timedelta(days=61 * k), 1234.5 + 0.25 * k)
             for k in range(4))  # fmt: skip
"""The objects' data: a date and an amount with decimals, both without a number format."""


def _objects_workbook(path: Path) -> None:
    """A timeline over ``SOLD``'s dates, March to June chosen, a slicer over its amounts and one
    over its dates, on the first sheet; their pivot tables on another."""
    import io

    import openpyxl
    import xlio
    import xlio.edit
    from openpyxl.styles import PatternFill

    from capture import timelines

    wb = openpyxl.Workbook()
    wb.active.title = "Sheet"
    for marker in OBJECT_MARKERS:
        wb.active[marker].fill = PatternFill("solid", fgColor="FFFF00FF")
    data = wb.create_sheet("Data")
    data.append(["Date", "Amount"])
    for record in SOLD:
        data.append(list(record))
    wb.create_sheet("Pivots")
    first = io.BytesIO()
    wb.save(first)
    amounts, dates, over_dates = _pivots()
    second, third = io.BytesIO(), io.BytesIO()
    with xlio.edit.open(io.BytesIO(first.getvalue()), platform="windows") as package:
        sheet = package.sheet("Pivots")
        for k, (field, refresh) in enumerate(
            (("Amount", amounts), ("Date", dates), ("Amount", amounts))
        ):
            sheet.add_pivot_table("Data!A1:B5", refresh, row=2, column=1 + 3 * k, rows=[field],
                                  values=[("Amount", "sum")], name=f"P{k + 1}",
                                  autofit_columns=False)  # fmt: skip
        package.save_to(second)
    with xlio.edit.open(io.BytesIO(second.getvalue()), platform="windows") as package:
        sheet = package.sheet("Sheet")

        def box(name: str) -> Any:
            left, top, width, height = (round(v * 12700) for v in OBJECT_BOXES[name])
            anchor = xlio.Anchor("absolute", pos=(left, top), ext=(width, height))
            return xlio.edit.DrawingBox(anchor, left, top, width, height)

        sheet.add_timeline("Date", [("Pivots", "P1")], {("Pivots", "P1"): over_dates},
                           box=box("timeline"), name="T1", caption="Date", level=2)  # fmt: skip
        slicers = (("dates", "Date", "P2", dates), ("amounts", "Amount", "P3", amounts))
        for name, field, table, refresh in slicers:
            sheet.add_slicer(field, [("Pivots", table)], {("Pivots", table): refresh},
                             box=box(name), name=name, caption=field)  # fmt: skip
        package.save_to(third)
    path.write_bytes(timelines._selected(third.getvalue()))


def _pivots() -> tuple[Any, Any, Any]:
    """The refreshes of a table by amount, one by date, and the first with its dates listed."""
    import xlio
    import xlio.edit
    from xlrecalc import pivot

    source = {"Date": [r[0] for r in SOLD], "Amount": [r[1] for r in SOLD]}

    def compute(field: str, **more: Any) -> Any:
        return pivot.compute(source, rows=[field], values=[("Amount", "sum")],
                             platform="windows", **more)  # fmt: skip

    def lines(found: Any) -> list[Any]:
        return [
            xlio.PivotLine(
                {"item": "data", "grand": "grand"}.get(line.kind) or "default", 0,
                tuple(xlio.ALL_ITEMS if m == pivot.ALL_ITEMS else m for m in line.members),
            )
            for line in found
        ]  # fmt: skip

    def refresh(result: Any) -> Any:
        return xlio.edit.PivotRefresh(
            source=source,
            items={n: [xlio.PivotItem("data", i.shared, i.value, missing=i.missing) for i in items]
                   for n, items in result.items.items()},
            shared_items=dict(result.shared_items), row_lines=lines(result.row_lines),
            column_lines=lines(result.column_lines), values=dict(result.values), refreshed_by=None,
        )  # fmt: skip

    amounts = compute("Amount", order="build")
    listed = compute("Amount", items={**amounts.items, "Date": []},
                     shared_items=amounts.shared_items)  # fmt: skip
    return refresh(amounts), refresh(compute("Date", order="build")), refresh(listed)


def build(folder: Path) -> list[Path]:
    """The workbooks into ``folder``."""
    import openpyxl
    from openpyxl.styles import PatternFill

    folder.mkdir(parents=True, exist_ok=True)
    _cells_workbook(folder / CELLS)
    _charts_workbook(folder / CHARTS_FILE)
    wb = openpyxl.Workbook()
    fill(wb.active)
    for marker in ("B2", "J20"):
        wb.active[marker].fill = PatternFill("solid", fgColor="FFFF00FF")
    wb.save(folder / WINDOW_FILE)
    _objects_workbook(folder / OBJECTS_FILE)
    wb = openpyxl.Workbook()
    fill_texts(wb.active)
    wb.save(folder / TEXTS_FILE)
    _pivots_workbook(folder / OBJECTS_FILE, folder / PIVOTS_FILE)
    _axes_workbook(folder / AXES_FILE)
    names = (CELLS, CHARTS_FILE, WINDOW_FILE, OBJECTS_FILE, TEXTS_FILE, PIVOTS_FILE,
             AXES_FILE)  # fmt: skip
    return [folder / n for n in names]


def chart_workbooks() -> list[tuple[str, list[charts.Case]]]:
    """The ``charts`` suite's workbooks read again in Germany's region, with their cases."""
    return [(n, part) for n, part in charts.workbooks() if CHART_FILES.fullmatch(n)]


# Running --------------------------------------------------------------------------------------


def check_region(region: str) -> str:
    """Stop unless Excel runs in ``region``; what ran it, from ``CAPTURE_LOCALE`` (JSON).

    A run in another region than the machine's own has its tag there (``region``).
    """
    from capture.edition import locale_description

    text = locale_description() or "{}"
    found = json.loads(text)
    given = found.get("region") or "en-US"
    if given != REGIONS[region] or found.get("regional_settings"):
        sys.exit(f"this run is of {REGIONS[region]}; Excel runs in {text}")
    return text


def run(region: str, parts: tuple[str, ...]) -> None:
    """Read ``parts`` in Excel for Mac, which must run in ``region`` (needs Excel)."""
    from capture.screen.run import capture, write_tsv
    from capture.screen.session import CONTAINER, ExcelSession, environment

    edition = os.environ.get("EXCEL_EDITION")
    if not edition:
        raise SystemExit("state the Excel edition (Excel > About Excel) in EXCEL_EDITION")
    locale = check_region(region)
    out = BUILD_DIR / region
    out.mkdir(parents=True, exist_ok=True)
    head = {**environment(edition), "platform": "mac", "region": REGIONS[region], "locale": locale}
    folder = CONTAINER / "sheetmosaic-capture"
    folder.mkdir(parents=True, exist_ok=True)

    def opened(source: Path) -> ExcelSession:
        path = folder / f"{os.getpid()}_{source.name}"
        shutil.copyfile(source, path)
        return ExcelSession(path, evidence=out / "evidence")

    build(out / "files")
    if "cells" in parts:
        session = opened(out / "files" / CELLS)
        try:
            with session:
                rows = session.read_cells([cell for _, _, cell in cells()])
        finally:
            session.path.unlink(missing_ok=True)
        write_tsv(out / "cells.tsv", head, rows)
    if "pivots" in parts:
        first = out / "files" / f"first_{PIVOTS_FILE}"
        _pivots_first(out / "files" / PIVOTS_FILE, first)
        session = opened(first)
        try:
            with session:
                rows = session.read_cells(pivot_cells())
        finally:
            session.path.unlink(missing_ok=True)
        write_tsv(out / "pivots.tsv", head, rows)
    for part, books in (
        ("charts", [(out / "files" / CHARTS_FILE, [(c.name, 1, len(c.values)) for c in CHARTS])]),
        ("again", [(charts.FILES / name, [(c.name, *charts._counts(c)) for c in listed])
                   for name, listed in chart_workbooks()]),
    ):  # fmt: skip
        if part not in parts:
            continue
        rows = []
        for source, listed in books:
            session = opened(source)
            try:
                with session:
                    for k, (name, series, points) in enumerate(listed):
                        rows += [(name, key, value)
                                 for key, value in session.read_chart(f"c{k}", series, points)
                                 if part == "charts" or key != "category.dates"]  # fmt: skip
            finally:
                session.path.unlink(missing_ok=True)
        write_tsv(out / f"{part}.tsv", head, rows)
    if "window" in parts:
        capture(fill, cells=text_style._cells(text_style.cases(GROUP)), out=out / "window",
                zooms=(100,), name=GROUP)  # fmt: skip
    if "objects" in parts:
        made = out / "files" / OBJECTS_FILE
        capture(lambda ws: None, cells=["A1"], out=out / "objects", markers=OBJECT_MARKERS,
                name="regional_objects",
                postprocess=lambda path: shutil.copyfile(made, path))  # fmt: skip
    if "axes" in parts:
        axes = out / "files" / AXES_FILE
        capture(lambda ws: None, cells=["A1"], out=out / "axes", markers=AXES_MARKERS,
                name="regional_axes",
                postprocess=lambda path: shutil.copyfile(axes, path))  # fmt: skip
    if "rules" in parts:
        listed = [rule_cell(r, c) for r in range(len(DRAWN_RULES)) for c in range(len(TEXTS))]
        capture(fill_rules, cells=listed, out=out / "rules", name="regional_rules")
    if "texts" in parts:
        capture(fill_texts, cells=[cell for _, cell in text_cells()], out=out / "texts",
                markers=TEXT_MARKERS, name="regional_texts")  # fmt: skip
    write(region, parts)


PARTS = ("cells", "charts", "again", "window", "objects", "rules", "texts", "pivots", "axes")
"""What a run reads: the cells, the charts, the ``charts`` suite's workbooks again, the window of
cells and a chart, the window of a timeline and slicers (a picture, read by eye), the window of
the rules that read numbers and texts, the window of the rules that compare words, the pivot
tables' cells, and the window of charts whose axes a region reads its own way (where each plot
starts and ends, measured in its picture)."""
PARTS_OF = {
    "de": PARTS[:6],
    "en": ("cells", "charts", "objects"),
    "es": ("cells", "charts", "window", "objects", "rules", "texts", "pivots"),
    "mx": ("cells", "charts", "window", "objects", "rules", "texts", "pivots"),
}
"""The parts a run of each region reads unless it is told others."""


def write(region: str, parts: tuple[str, ...]) -> None:
    """Write the Mac's files from a run's saved reads (no Excel)."""
    from capture.screen.run import header, load

    out = BUILD_DIR / region
    if "cells" in parts:
        head, rows = _saved(out / "cells.tsv")
        found = {(cell, key): value for cell, key, value in rows}
        write_cells(CAPTURES / f"regional_cells_{region}.tsv", head, found)
    for part, name in (("charts", f"regional_charts_{region}"), ("again", f"charts_{region}")):
        if part in parts:
            head, rows = _saved(out / f"{part}.tsv")
            named = (CHARTS_SUITE, CHARTS_SOURCE) if part == "charts" else ()
            charts.write_parts(CAPTURES / f"{name}.tsv", head, rows, *named)
    if "rules" in parts:
        _write_rules(region, out / "rules", os.environ.get("SHEETMOSAIC_CAPTURE_OPEN", "script"))
    if "axes" in parts:
        _write_axes(region, out / "axes", os.environ.get("SHEETMOSAIC_CAPTURE_OPEN", "script"))
    if "pivots" in parts:
        head, rows = _saved(out / "pivots.tsv")
        texts = {cell: value for cell, key, value in rows if key == "geometry.text"}
        write_pivots(CAPTURES / f"regional_pivots_{region}.tsv", head, texts)
    if "texts" in parts:
        _write_texts(region, out / "texts")
    if "window" in parts:
        first = {**header(out / "window"), "region": REGIONS[region]}
        records = [r for cap in load(out / "window") for r in text_style.group_records(cap, GROUP)]
        head = [f"# {key}: {value}" for key, value in first.items()
                if key not in ("markers", "suite", "workbooks_open_after", "zooms")]  # fmt: skip
        write_window(CAPTURES / f"regional_window_{region}.tsv", head, records)


def pivot_cells() -> list[str]:
    from openpyxl.utils import get_column_letter, range_boundaries

    first, top, last, bottom = range_boundaries(PIVOT_AREA)
    return [f"{get_column_letter(c)}{r}" for r in range(top, bottom + 1)
            for c in range(first, last + 1)]  # fmt: skip


def write_pivots(path: Path, head: list[str], texts: dict[str, str]) -> None:
    """``regional_pivots_<region>.tsv``: a line a cell of the pivot tables that shows a text."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n# suite: regional_pivots\ncell\ttext\n")
        for cell in pivot_cells():
            if texts.get(cell):
                out.write(f"{cell}\t{texts[cell]}\n")


def write_texts(path: Path, head: list[str], fills: dict[str, tuple[str, str]]) -> None:
    """``regional_texts_<region>.tsv``: a line a cell, the fill Excel says it displays and, from
    a window, the one drawn."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n# suite: regional_texts\ncase\tcell\tread\tdrawn\n")
        for case, cell in text_cells():
            out.write("\t".join((case, cell, *fills[cell])) + "\n")


def _write_rules(region: str, source: Path, opened: str) -> None:
    """``regional_rules_<region>.tsv``: a line a cell, the fill Excel's scripting says it displays
    and the one the window shows (a pixel near the cell's top right corner)."""
    from capture.screen.run import header, load

    (cap,) = load(source)
    path = CAPTURES / f"regional_rules_{region}{'_opened' if opened == 'system' else ''}.tsv"
    with path.open("w", encoding="utf-8", newline="\n") as out:
        for key, value in {**header(source), "region": REGIONS[region]}.items():
            if key not in ("markers", "suite", "workbooks_open_after", "zooms"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: regional_rules\ncase\tcell\ttext\tread\tdrawn\n")
        for r, rule in enumerate(DRAWN_RULES):
            for c, value in enumerate(TEXTS):
                cell = rule_cell(r, c)
                pixel = cap.pixel(cap.edge(cell, "right") - 3, cap.edge(cell, "top") + 3)
                shown = (cap.value(cell, "geometry.text") or "",
                         (cap.value(cell, "display.fill") or "").replace(" ", ""),
                         ",".join(map(str, pixel)))  # fmt: skip
                out.write("\t".join((f"{rule.name} {value!r}", cell, *shown)) + "\n")
    print(f"{len(DRAWN_RULES) * len(TEXTS)} cells written to {path}")


def _write_texts(region: str, source: Path) -> None:
    """``regional_texts_<region>.tsv`` from the Mac's window, read and drawn as the rules' are."""
    from capture.screen.run import header, load

    (cap,) = load(source)
    fills = {}
    for _, cell in text_cells():
        pixel = cap.pixel(cap.edge(cell, "right") - 3, cap.edge(cell, "top") + 3)
        read = (cap.value(cell, "display.fill") or "").replace(" ", "")
        fills[cell] = (read, ",".join(map(str, pixel)))
    first = {**header(source), "region": REGIONS[region]}
    head = [f"# {key}: {value}" for key, value in first.items()
            if key not in ("markers", "suite", "workbooks_open_after", "zooms")]  # fmt: skip
    write_texts(CAPTURES / f"regional_texts_{region}.tsv", head, fills)


def _plot_edges(cap: Any, left: float, top: float) -> tuple[float, float]:
    """The ends of the plot's top gridline in a picture, in points from the left edge of the chart
    whose corner is expected at ``left``, ``top`` (points): how wide its axis labels and its legend
    are. The edge is the middle of the frame's line, found within 4 points."""
    from capture.screen.run import luma
    from capture.screen.run import runs as screen_runs

    x0, x1 = round(cap.grid.x(left)), round(cap.grid.x(left + 425))
    middle = round(cap.grid.y(top + 100))
    frame = [x for x in range(x0 - 8, x0 + 9) if luma(cap.image.pixel(x, middle)) < 180]
    best = (0, 0)
    for y in range(round(cap.grid.y(top + 9)), round(cap.grid.y(top + 14))):
        dark = [luma(cap.image.pixel(x, y)) < 100 for x in range(x0, x1)]
        for line, start, length in screen_runs(dark):
            if line and length > best[1] - best[0]:
                best = (start, start + length)
    edge = (frame[0] + frame[-1] + 1) / 2 - x0
    # the gridline starts at the outer side of the axis's line, a point wide
    return (best[0] + 1 - edge) / 2, (best[1] - edge) / 2


def _write_axes(region: str, source: Path, opened: str) -> None:
    """``regional_axes_<region>.tsv``: where each chart's plot starts and ends in the window."""
    from capture.screen.run import header, load

    (cap,) = load(source)
    first, last = (cap.geometry[m] for m in AXES_MARKERS)
    wide, high = (last["left"] - first["left"]) / 39, (last["top"] - first["top"]) / 39
    rows = []
    for row, cached in ((3, "no"), (21, "yes")):
        for k, chart in enumerate(AXES):
            ends = _plot_edges(cap, wide * (1 + 9 * k), high * (row - 1))
            rows.append((chart.name, cached, *(f"{v:g}" for v in ends)))
    path = CAPTURES / f"regional_axes_{region}{'_opened' if opened == 'system' else ''}.tsv"
    with path.open("w", encoding="utf-8", newline="\n") as out:
        for key, value in {**header(source), "region": REGIONS[region]}.items():
            if key not in ("markers", "suite", "workbooks_open_after", "zooms"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: regional_axes\ncase\tcached\tleft\tright\n")
        out.writelines("\t".join(r) + "\n" for r in rows)
    print(f"{len(rows)} charts written to {path}")


def _saved(path: Path) -> tuple[list[str], list[tuple[str, str, str]]]:
    """A run's reads (``write_tsv``): the header lines and the rows."""
    head, rows = [], []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("# "):
            head.append(line)
        elif line and line != "cell\tproperty\tvalue":
            a, b, c = [*line.split("\t"), ""][:3]
            rows.append((a, b, c))
    return head, rows


def write_cells(path: Path, head: list[str], found: dict[tuple[str, str], str]) -> None:
    """``regional_cells_<region>.tsv``: a line a cell, its text and the fill it displays."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n# suite: regional_cells\nkind\tcase\tcell\ttext\tfill\n")
        for kind, case, cell in cells():
            fill = found.get((cell, "display.fill"), "").replace(" ", "")
            text = found.get((cell, "geometry.text"), "")
            out.write("\t".join((kind, case, cell, text, fill if kind == "rule" else "")) + "\n")
    print(f"{len(cells())} cells written to {path}")


def write_window(path: Path, head: list[str], records: list[dict[str, str]]) -> None:
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n# suite: regional_window\n")
        out.write("\t".join(text_style.COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in text_style.COLUMNS) + "\n")
    print(f"{len(records)} rows written to {path}")


def main(argv: list[str]) -> int:
    region = ("region", {"choices": tuple(REGIONS), "help": "the region Excel runs in"})
    parts = cli.groups(PARTS)[0]
    args = cli.parse(
        argv, __doc__, {"build": cli.FOLDER, "run": (region, parts), "read": (region, parts)}
    )
    if args.action == "build":
        for path in build(args.folder):
            print(path)
        return 0
    chosen = tuple(args.groups) or PARTS_OF[args.region]
    if args.action == "run":
        run(args.region, chosen)
    else:
        write(args.region, chosen)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
