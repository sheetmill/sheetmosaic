"""Capture which cells Excel marks under each conditional formatting rule type (display format).

    uv run --group capture python -m capture.cf_rules build PATH  # the workbook only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.cf_rules run
    uv run --group capture python -m capture.cf_rules read  # the saved reads again

ARCHITECTURE.md §4.21. One workbook, one sheet. Each case (:data:`CASES`) is one row: its values
from column B on (:data:`FIRST`), an operand in column A where the case names one, and one rule
whose format is a red fill (``bgColor`` ``FF0000``) over the case's range, so that a cell Excel
marks displays a red fill and no other cell does. The cells hold no fill of their own. Values are
numbers, text, logicals, blanks (no cell) and formulas, which openpyxl writes without a cached
value: Excel computes them on opening, as sheetmosaic does (``=NA()`` an error, ``=""`` empty text,
``=TODAY()+k`` a date ``k`` days from the day of the run). Groups, in :data:`CASES` order:

- ``cellIs``: the eight operators over numbers, numbers as text, text, a logical, a blank and an
  error; ``between`` with its bounds given high first; text bounds; an operand in column A,
  absolute and relative.
- ``expression``: constant results (TRUE, FALSE, 1, 0, the texts ``"TRUE"`` and ``"x"``, an
  error), a relative and a mixed reference, functions of the cell (``ISBLANK``, ``COUNTIF``,
  ``MOD(COLUMN())``), and one xlrecalc does not compute (``INFO``).
- ``base``: an expression rule over two areas, in both orders, across columns and across rows,
  whose relative reference marks different cells when measured from the first area's top-left
  than from the top-left of the box around both.
- ``text``: ``containsText``, ``notContainsText``, ``beginsWith``, ``endsWith`` with the formula
  Excel writes for each, ``?`` and ``*`` in the text, and one ``containsText`` rule whose
  formula is ``TRUE``, which tells the formula from the attribute.
- ``blanks``: ``containsBlanks``, ``notContainsBlanks``, ``containsErrors``,
  ``notContainsErrors`` over a blank, empty text, spaces, text, zero and two errors.
- ``period``: the ten ``timePeriod`` values over dates around the day of the run (a time of day
  included), and ``today`` with the formula ``FALSE``.
- ``rank``: ``top10`` (rank, percent, bottom, ties, two areas ranked together) and
  ``aboveAverage`` (above, below, ``equalAverage``, one standard deviation above and below).
- ``unique``: ``duplicateValues`` and ``uniqueValues`` over text in two cases, a number and its
  text, logicals and their text, two errors, blanks and numbers equal to 15 digits.

The formulas the text, blank and period rules carry are the forms Excel writes for those types,
unverified (no capture in this repository yet of a file Excel saved with them).

Measured for every value cell: ``display format``'s fill (``r,g,b``; ``marked`` is 1 where it is
red) and font color, and the text the cell shows (``string value``). ``run`` saves Excel's reads
in ``capture/build/cf_rules/formats.tsv``; ``read`` writes ``tests/captures/cf_rules.tsv``, one
row per value cell, from them. No screenshot, no clipboard, no marker colors. The Windows job
(``capture.job`` group ``cf_rules``) reads the same properties with ``read_format display``.
"""

from __future__ import annotations

import os
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import Rule
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter

from capture import cli, xmlform

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_rules"
OUTPUT = ROOT / "tests" / "captures" / "cf_rules.tsv"
WORKBOOK = "cf_rules.xlsx"
SHEET = "rules"
FIRST = 2
"""The column of a case's first value (B); column A holds its operand."""
TOP = 2
"""The sheet row of the first case."""
RED = "FF0000"
COLUMNS = ("group", "case", "cell", "value", "fill", "font_color", "text", "marked")

NA, DIV, EMPTY = "=NA()", "=1/0", '=""'

MIXED = (1, 2, 3, 4, 5, "3", "abc", True, None, NA)
"""The values every operator is asked over: numbers, a number as text, text, a logical, a blank
and an error."""


@dataclass(frozen=True)
class Case:
    """One row: its rule over ``ranges`` (``{r}`` the case's row; ``None``: every value cell)."""

    group: str
    name: str
    values: tuple[Any, ...]
    rule: dict[str, Any]
    ranges: str | None = None
    operand: Any = None
    """Column A's value, for a rule that reads it."""
    formulas: tuple[str, ...] = field(default=())
    """The rule's formulas, ``{r}`` the case's row and ``{c}`` its first value cell."""


def _cell_is(op: str, *bounds: str, values: tuple[Any, ...] = MIXED, name: str = "") -> Case:
    rule = {"type": "cellIs", "operator": op}
    return Case("cellIs", name or f"{op} {' '.join(bounds)}", values, rule, formulas=bounds)


def _expr(formula: str, values: tuple[Any, ...] = MIXED, name: str = "") -> Case:
    return Case("expression", name or formula, values, {"type": "expression"}, formulas=(formula,))


def _text(kind: str, operator: str, text: str, formula: str, values: tuple[Any, ...]) -> Case:
    rule = {"type": kind, "operator": operator, "text": text}
    return Case("text", f"{kind} {text!r}", values, rule, formulas=(formula,))


TEXTS = ("abc", "xABx", "ab", "AB", "ba", 1, 12, True, None, NA)
WILD = ("abc", "axc", "a?c", "ac", "a*c", "aXYc", 1)
BLANKS = (None, EMPTY, "  ", "x", 0, NA, DIV)
"""``"  "`` is written without ``xml:space="preserve"`` (``_area_order``): Excel reads it as empty
text, as sheetmosaic does."""
PERIOD_DAYS = (-40, -8, -7, -6, -1, 0, "=TODAY()+0.5", 1, 6, 7, 8, 40, None)
RANKED = (5, 3, 9, 1, 9, 7, "x", True, None, NA, 2)
AVERAGED = (1, 2, 3, 4, 10, "x", None, 4.0)
DUPES = ("a", "A", 1, "1", True, "TRUE", NA, NA, None, None, 2.000000000000001, 2, 2.0000000000001)

PERIODS = {
    "today": "FLOOR({c},1)=TODAY()",
    "yesterday": "FLOOR({c},1)=TODAY()-1",
    "tomorrow": "FLOOR({c},1)=TODAY()+1",
    "last7Days": "AND(TODAY()-FLOOR({c},1)<=6,FLOOR({c},1)<=TODAY())",
    "thisWeek": "AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,"
    "ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))",
    "lastWeek": "AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),"
    "TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))",
    "nextWeek": "AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),"
    "ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))",
    "thisMonth": "AND(MONTH({c})=MONTH(TODAY()),YEAR({c})=YEAR(TODAY()))",
    "lastMonth": "AND(MONTH({c})=MONTH(EDATE(TODAY(),0-1)),YEAR({c})=YEAR(EDATE(TODAY(),0-1)))",
    "nextMonth": "AND(MONTH({c})=MONTH(EDATE(TODAY(),0+1)),YEAR({c})=YEAR(EDATE(TODAY(),0+1)))",
}


def _dates() -> tuple[Any, ...]:
    return tuple(d if not isinstance(d, int) else f"=TODAY(){d:+d}" for d in PERIOD_DAYS)


def _period(period: str, formula: str | None = None) -> Case:
    rule = {"type": "timePeriod", "timePeriod": period}
    name = period if formula is None else f"{period}, formula {formula}"
    return Case("period", name, _dates(), rule, formulas=(formula or PERIODS[period],))


def _rank(
    name: str, values: tuple[Any, ...] = RANKED, ranges: str | None = None, **rule: Any
) -> Case:
    return Case("rank", name, values, rule, ranges=ranges)


def _unique(kind: str) -> Case:
    return Case("unique", kind, DUPES, {"type": kind})


CASES: tuple[Case, ...] = (
    *(
        _cell_is(op, "3")
        for op in (
            "equal",
            "notEqual",
            "greaterThan",
            "greaterThanOrEqual",
            "lessThan",
            "lessThanOrEqual",
        )
    ),
    _cell_is("between", "2", "4"),
    _cell_is("notBetween", "2", "4"),
    _cell_is("between", "4", "2", name="between 4 2 (bounds high first)"),
    _cell_is("equal", '"abc"', values=("abc", "ABC", "abd", "ab", 1, True, None, NA)),
    _cell_is("greaterThan", '"b"', values=("a", "c", "B", "C", 1, 1000, True, None)),
    _cell_is("lessThan", "TRUE", values=(True, False, "x", 1, None)),
    Case(
        "cellIs",
        "equal $A$r (absolute operand)",
        MIXED,
        {"type": "cellIs", "operator": "equal"},
        operand=3,
        formulas=("$A${r}",),
    ),
    Case(
        "cellIs",
        "greaterThan A{r} (relative operand)",
        (1, 2, 1, 3, 3, 0, 5),
        {"type": "cellIs", "operator": "greaterThan"},
        operand=0,
        formulas=("A{r}",),
    ),
    _expr("TRUE"),
    _expr("FALSE"),
    _expr("1"),
    _expr("0"),
    _expr('"TRUE"'),
    _expr('"x"'),
    _expr("NA()"),
    _expr("{c}>2"),
    _expr("$B{r}>2", name="$B{r}>2 (column fixed)"),
    _expr("{c}", name="the cell itself"),
    _expr("ISBLANK({c})"),
    _expr('{c}=""', name='{c}="" (blank and empty text)', values=BLANKS),
    _expr("COUNTIF($B{r}:$K{r},{c})>1"),
    _expr("MOD(COLUMN(),2)=0"),
    _expr('INFO("osversion")<>""', name="INFO (not computed by xlrecalc)"),
    Case(
        "base",
        "areas D:E then B:C, B{r}=1",
        (1, 0, 0, 1, 1),
        {"type": "expression"},
        ranges="D{r}:E{r} B{r}:C{r}",
        formulas=("B{r}=1",),
    ),
    Case(
        "base",
        "areas B:C then D:E, B{r}=1",
        (1, 0, 0, 1, 1),
        {"type": "expression"},
        ranges="B{r}:C{r} D{r}:E{r}",
        formulas=("B{r}=1",),
    ),
    Case(
        "base",
        "areas F then B:C, B{r}=1",
        (1, 1, 0, 0, 1),
        {"type": "expression"},
        ranges="F{r} B{r}:C{r}",
        formulas=("B{r}=1",),
    ),
    _text("containsText", "containsText", "ab", 'NOT(ISERROR(SEARCH("ab",{c})))', TEXTS),
    _text("notContainsText", "notContains", "ab", 'ISERROR(SEARCH("ab",{c}))', TEXTS),
    _text("beginsWith", "beginsWith", "ab", 'LEFT({c},LEN("ab"))="ab"', TEXTS),
    _text("endsWith", "endsWith", "ab", 'RIGHT({c},LEN("ab"))="ab"', TEXTS),
    _text("containsText", "containsText", "a?c", 'NOT(ISERROR(SEARCH("a?c",{c})))', WILD),
    _text("containsText", "containsText", "a*c", 'NOT(ISERROR(SEARCH("a*c",{c})))', WILD),
    Case(
        "text",
        "containsText 'zz', formula TRUE",
        TEXTS,
        {"type": "containsText", "operator": "containsText", "text": "zz"},
        formulas=("TRUE",),
    ),
    Case(
        "blanks",
        "containsBlanks",
        BLANKS,
        {"type": "containsBlanks"},
        formulas=("LEN(TRIM({c}))=0",),
    ),
    Case(
        "blanks",
        "notContainsBlanks",
        BLANKS,
        {"type": "notContainsBlanks"},
        formulas=("LEN(TRIM({c}))>0",),
    ),
    Case(
        "blanks", "containsErrors", BLANKS, {"type": "containsErrors"}, formulas=("ISERROR({c})",)
    ),
    Case(
        "blanks",
        "notContainsErrors",
        BLANKS,
        {"type": "notContainsErrors"},
        formulas=("NOT(ISERROR({c}))",),
    ),
    *(_period(p) for p in PERIODS),
    _period("today", "FALSE"),
    _rank("top 3", type="top10", rank=3),
    _rank("bottom 2", type="top10", rank=2, bottom=True),
    _rank("top 20 percent", type="top10", rank=20, percent=True),
    _rank("bottom 10 percent", type="top10", rank=10, percent=True, bottom=True),
    _rank(
        "top 2 over two areas",
        (9, 1, 2, 0, 8, 3, 7),
        ranges="B{r}:D{r} F{r}:H{r}",
        type="top10",
        rank=2,
    ),
    _rank("above average", AVERAGED, type="aboveAverage"),
    _rank("below average", AVERAGED, type="aboveAverage", aboveAverage=False),
    _rank("above or equal", (1, 2, 3, 4, 5), type="aboveAverage", equalAverage=True),
    _rank("1 sd above", AVERAGED, type="aboveAverage", stdDev=1),
    _rank("1 sd below", AVERAGED, type="aboveAverage", aboveAverage=False, stdDev=1),
    _unique("duplicateValues"),
    _unique("uniqueValues"),
)


def row_of(case: Case) -> int:
    return TOP + CASES.index(case)


def cells_of(case: Case) -> list[str]:
    """The case's value cells, left to right."""
    row = row_of(case)
    return [f"{get_column_letter(FIRST + k)}{row}" for k in range(len(case.values))]


def _ranges(case: Case) -> str:
    row = row_of(case)
    if case.ranges is not None:
        return case.ranges.format(r=row)
    return f"{get_column_letter(FIRST)}{row}:{get_column_letter(FIRST + len(case.values) - 1)}{row}"


def _formula(text: str, case: Case) -> str:
    # The rule's relative references are written from the top-left of its first area.
    first = _ranges(case).split()[0].split(":")[0]
    return text.format(r=row_of(case), c=first)


def fill(ws: Any) -> None:
    """Write every case into ``ws``."""
    ws.title = SHEET
    red = DifferentialStyle(fill=PatternFill(bgColor="FF" + RED))
    for case in CASES:
        row = row_of(case)
        if case.operand is not None:
            ws.cell(row, 1, case.operand)
        for k, value in enumerate(case.values):
            if value is not None:
                ws.cell(row, FIRST + k, value)
        formulas = [_formula(f, case) for f in case.formulas]
        rule = Rule(dxf=red, formula=formulas, **case.rule)
        ws.conditional_formatting.add(_ranges(case), rule)


def build(path: Path) -> Path:
    """Write the workbook at ``path``; return it."""
    wb = openpyxl.Workbook()
    fill(wb.active)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    _area_order(path)
    return path


def _area_order(path: Path) -> None:
    """Write each range in the case's order: openpyxl keeps a range's areas as a set.

    The sheet is also written in the standard library writer's form whichever writer openpyxl
    used: that writer stores a text of spaces without ``xml:space="preserve"``, which Excel reads
    as empty text, and the captures were taken of that form; lxml's writer adds the attribute,
    and the cell would hold its spaces.
    """
    orders = {frozenset(_ranges(c).split()): _ranges(c) for c in CASES if " " in _ranges(c)}
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]

    def ordered(match: re.Match[str]) -> str:
        return f'sqref="{orders.get(frozenset(match.group(1).split()), match.group(1))}"'

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                text = text.replace('<t xml:space="preserve">', "<t>")
                data = re.sub(r'sqref="([^"]*)"', ordered, text).encode("utf-8")
            archive.writestr(info, data)


def all_cells() -> list[str]:
    return [cell for case in CASES for cell in cells_of(case)]


def run() -> None:
    """Open the workbook alone and read every value cell's display format (needs Excel)."""
    from capture.screen.run import write_tsv
    from capture.screen.session import CONTAINER, ExcelSession, environment

    edition = os.environ.get("EXCEL_EDITION")
    if not edition:
        raise SystemExit("state the Excel edition (Excel > About Excel) in EXCEL_EDITION")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    (CONTAINER / "sheetmosaic-capture").mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "sheetmosaic-capture" / f"cf_rules_{os.getpid()}.xlsx"
    found = environment(edition)
    session = ExcelSession(path, evidence=BUILD_DIR / "excel_timeouts")
    try:
        build(path)
        with session:
            rows = session.read_cells(all_cells())
    finally:
        path.unlink(missing_ok=True)
    found["suite"] = "cf_rules"
    found["workbooks_open_after"] = session.open_after or "unknown"
    write_tsv(BUILD_DIR / "formats.tsv", found, rows)
    write()


def reads(path: Path) -> tuple[dict[str, str], dict[tuple[str, str], str]]:
    """A ``formats.tsv``'s header and its reads by (cell, property)."""
    head: dict[str, str] = {}
    found: dict[tuple[str, str], str] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("# "):
            key, _, value = line[2:].partition(": ")
            head[key] = value
        elif line and line != "cell\tproperty\tvalue":
            cell, prop, value = [*line.split("\t"), ""][:3]
            found[(cell, prop)] = value
    return head, found


def records(found: dict[tuple[str, str], str]) -> list[dict[str, str]]:
    """One record per value cell, in case order."""
    out = []
    for case in CASES:
        for cell, value in zip(cells_of(case), case.values, strict=True):
            shown = found.get((cell, "display.fill"))
            if shown is None:
                raise ValueError(f"no display fill read for {cell} ({case.name})")
            out.append(
                {
                    "group": case.group,
                    "case": case.name,
                    "cell": cell,
                    "value": _value_text(value),
                    "fill": shown,
                    "font_color": found.get((cell, "display.font_color"), ""),
                    "text": found.get((cell, "geometry.text"), ""),
                    "marked": "1" if shown.replace(" ", "") == "255,0,0" else "0",
                }
            )
    return out


def _value_text(value: Any) -> str:
    if value is None:
        return "(blank)"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, str) and not value.startswith("="):
        return repr(value)
    return str(value)


def write(formats: Path | None = None, output: Path = OUTPUT) -> None:
    """Write ``cf_rules.tsv`` from a run's ``formats.tsv`` (no Excel)."""
    formats = formats or BUILD_DIR / "formats.tsv"
    if not formats.exists():
        sys.exit(f"not captured yet: no {formats}")
    head, found = reads(formats)
    lines = ["# platform: mac"] + [
        f"# {key}: {head[key]}"
        for key in ("excel", "build", "edition", "channel", "macos", "date")
        if key in head
    ]
    lines.append("# method: display format and string value (AppleScript)")
    write_records(output, lines, records(found))


def write_records(output: Path, head: list[str], found: list[dict[str, str]]) -> None:
    """``cf_rules.tsv``: the ``head`` lines, then one row per value cell."""
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n")
        out.write(
            "# group, case: the case (CASES in capture/cf_rules.py); cell: a value cell; value: "
            "what it holds (a formula computed on opening); fill, font_color: the display "
            "format's (r,g,b); text: the text the cell shows; marked: 1 where the fill is the "
            "rule's red\n"
        )
        out.write("# suite: cf_rules\n" + "\t".join(COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record[c] for c in COLUMNS) + "\n")
    print(f"{len(found)} cells written to {output}")


def box() -> str:
    """The range around every value cell."""
    last_row = TOP + len(CASES) - 1
    last_col = FIRST + max(len(c.values) for c in CASES) - 1
    return f"{get_column_letter(FIRST)}{TOP}:{get_column_letter(last_col)}{last_row}"


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        print(f"{len(all_cells())} cells in {build(args.folder)}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
