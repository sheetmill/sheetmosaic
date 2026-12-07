"""Capture how Excel combines conditional formats with each other and with a cell's own format.

    uv run --group capture python -m capture.cf_stacking build PATH  # the workbook only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.cf_stacking run
    uv run --group capture python -m capture.cf_stacking read  # the saved reads again

ARCHITECTURE.md §4.21. One workbook, one sheet. Each case (:data:`CASES`) is one cell in column
B, a row each, holding a value, its own format where the case gives one, and one or more rules
whose formulas are the constants ``TRUE`` or ``FALSE``, so that which rules are true is fixed and
only how Excel combines their formats is asked. Rules are written in priority order (the first
highest). The last cases are cells of a table in TableStyleMedium2 (header and data rows), with
rules over them. Groups:

- ``priority``: two or three rules setting the same property or different ones, true or false,
  with ``stopIfTrue`` on a true rule and on a false one, and a rule that un-bolds
  (``<b val="0"/>``) over a higher bold one.
- ``own``: a rule's fill, font and number format over the cell's own (a solid fill, a pattern,
  bold and italic, a font color, a number format, an alignment, strikethrough, a border).
- ``fills``: a rule's fill as ``bgColor`` alone, ``solid`` with only ``fgColor``, ``solid`` with
  both, a pattern with both colors, and a gradient.
- ``font``: each font property a rule sets: size, name, superscript, double underline,
  strikethrough, a theme color, a number format with a color section beside a font color.
- ``table``: a rule's fill and font over a table's header and data cells, and a rule that
  un-bolds the header.

Measured for every case cell: ``display format``'s fill, pattern, font color, bold, italic,
underline, strikethrough, font name and size, horizontal alignment, and the text the cell shows
(``string value``). Excel for Mac's display format holds no borders, so the border cases are read
on Windows only (the job group ``cf_stacking`` reads ``borders.<edge>``); the Mac's need the
screen. ``run`` saves the reads in ``capture/build/cf_stacking/formats.tsv``; ``read`` writes
``tests/captures/cf_stacking.tsv``, one row per case.
"""

from __future__ import annotations

import os
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Color, Font, GradientFill, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.worksheet.table import Table, TableStyleInfo

from capture import cli, xmlform

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_stacking"
OUTPUT = ROOT / "tests" / "captures" / "cf_stacking.tsv"
WORKBOOK = "cf_stacking.xlsx"
SHEET = "stacking"
COLUMN = 2
"""Column B: every case's cell."""
TOP = 2
READS = (
    "fill", "pattern", "font_color", "bold", "italic", "underline", "strike", "font_name",
    "font_size", "h_align",
)  # fmt: skip
"""The display format's properties read, as ``capture/screen/excel.applescript`` names them."""
EDGES = ("left", "top", "bottom", "right")
COLUMNS = ("group", "case", "cell", *READS, "text")

RED, GREEN, BLUE, YELLOW = "FFFF0000", "FF00B050", "FF0070C0", "FFFFFF00"


def solid(color: str) -> PatternFill:
    """A fill as Excel writes a conditional format's: ``bgColor`` alone."""
    return PatternFill(bgColor=color)


@dataclass(frozen=True)
class R:
    """A rule: true or false, its format's parts, ``stopIfTrue``."""

    true: bool
    fill: Any = None
    font: Font | None = None
    number_format: str | None = None
    alignment: Alignment | None = None
    border: Border | None = None
    stop: bool = False


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    rules: tuple[R, ...]
    value: Any = 0.5
    own: dict[str, Any] | None = None
    """The cell's own format: openpyxl cell attributes (``fill``, ``font``, ``number_format``,
    ``alignment``, ``border``)."""


UNBOLD = Font(condense=True)
"""``<b val="0"/>``, which openpyxl does not write for a format: written as ``condense`` and
rewritten (``_unbold``), no case setting ``condense`` itself."""
THIN_RED = Side(style="thin", color=RED)
MEDIUM_BLUE = Side(style="medium", color=BLUE)

CASES: tuple[Case, ...] = (
    Case("priority", "fill over fill", (R(True, fill=solid(RED)), R(True, fill=solid(GREEN)))),
    Case(
        "priority",
        "bold beside a lower fill",
        (R(True, font=Font(b=True)), R(True, fill=solid(GREEN))),
    ),
    Case(
        "priority", "false fill over fill", (R(False, fill=solid(RED)), R(True, fill=solid(GREEN)))
    ),
    Case(
        "priority",
        "color over color",
        (R(True, font=Font(color=BLUE)), R(True, font=Font(color=RED))),
    ),
    Case(
        "priority", "stop: true", (R(True, fill=solid(RED), stop=True), R(True, font=Font(i=True)))
    ),
    Case(
        "priority",
        "stop: false",
        (R(False, fill=solid(RED), stop=True), R(True, font=Font(i=True))),
    ),
    Case(
        "priority",
        "stop in the middle",
        (
            R(True, font=Font(i=True)),
            R(True, font=Font(b=True), stop=True),
            R(True, font=Font(u="single")),
        ),
    ),
    Case("priority", "un-bold over bold", (R(True, font=UNBOLD), R(True, font=Font(b=True)))),
    Case("priority", "bold over un-bold", (R(True, font=Font(b=True)), R(True, font=UNBOLD))),
    Case("priority", "un-bold over own bold", (R(True, font=UNBOLD),), own={"font": Font(b=True)}),
    Case(
        "own",
        "fill over own fill",
        (R(True, fill=solid(RED)),),
        own={"fill": PatternFill("solid", fgColor=YELLOW)},
    ),
    Case(
        "own",
        "fill over own pattern",
        (R(True, fill=solid(RED)),),
        own={"fill": PatternFill("darkGrid", fgColor=BLUE, bgColor=YELLOW)},
    ),
    Case(
        "own",
        "underline beside own bold italic",
        (R(True, font=Font(u="single")),),
        own={"font": Font(b=True, i=True)},
    ),
    Case(
        "own",
        "no color over own color",
        (R(True, font=Font(b=True)),),
        own={"font": Font(color=GREEN)},
    ),
    Case(
        "own",
        "color over own color",
        (R(True, font=Font(color=RED)),),
        own={"font": Font(color=GREEN)},
    ),
    Case(
        "own",
        "number format over own",
        (R(True, number_format="0%"),),
        own={"number_format": "0.00"},
    ),
    Case(
        "own",
        "number format, false",
        (R(False, number_format="0%"),),
        own={"number_format": "0.00"},
    ),
    Case(
        "own",
        "alignment over own",
        (R(True, alignment=Alignment(horizontal="center")),),
        own={"alignment": Alignment(horizontal="left")},
    ),
    Case(
        "own",
        "un-strike over own strike",
        (R(True, font=Font(strike=False)),),
        own={"font": Font(strike=True)},
    ),
    Case(
        "own",
        "top side over own sides",
        (R(True, border=Border(top=MEDIUM_BLUE)),),
        own={"border": Border(left=THIN_RED, top=THIN_RED)},
    ),
    Case(
        "own",
        "sides of two rules",
        (
            R(True, border=Border(left=MEDIUM_BLUE)),
            R(True, border=Border(left=THIN_RED, bottom=THIN_RED)),
        ),
    ),
    Case("fills", "bgColor alone", (R(True, fill=PatternFill(bgColor=RED)),)),
    Case("fills", "solid, fgColor only", (R(True, fill=PatternFill("solid", fgColor=RED)),)),
    Case(
        "fills",
        "solid, both colors",
        (R(True, fill=PatternFill("solid", fgColor=RED, bgColor=GREEN)),),
    ),
    Case(
        "fills",
        "pattern, both colors",
        (R(True, fill=PatternFill("lightGrid", fgColor=BLUE, bgColor=YELLOW)),),
    ),
    Case("fills", "gradient", (R(True, fill=GradientFill(stop=(RED, BLUE))),)),
    Case("font", "size 16", (R(True, font=Font(sz=16)),)),
    Case("font", "name Arial", (R(True, font=Font(name="Arial")),)),
    Case("font", "superscript", (R(True, font=Font(vertAlign="superscript")),)),
    Case("font", "double underline", (R(True, font=Font(u="double")),)),
    Case("font", "strikethrough", (R(True, font=Font(strike=True)),)),
    Case("font", "theme color 5", (R(True, font=Font(color=Color(theme=5))),)),
    Case(
        "font",
        "format color and font color",
        (R(True, number_format="[Blue]0.00", font=Font(color=RED)),),
    ),
    Case("font", "format color alone", (R(True, number_format="[Blue]0.00"),)),
    Case(
        "font", "two number formats", (R(True, number_format="0.0"), R(True, number_format="0.000"))
    ),
)

TABLE_RULES: tuple[tuple[str, str, tuple[R, ...]], ...] = (
    ("header fill", "Head1", (R(True, fill=solid(RED)),)),
    ("header un-bold, red", "Head2", (R(True, font=Font(condense=True, color=RED)),)),
    ("data fill", 1, (R(True, fill=solid(YELLOW)),)),
    ("data font color", 2, (R(True, font=Font(color=RED)),)),
)
"""Table cases: name, value, rules; the first two are the header row's cells, the rest a data
row's, side by side from column B."""


def row_of(case: Case) -> int:
    return TOP + CASES.index(case)


TABLE_TOP = TOP + len(CASES) + 2


def table_cells() -> list[tuple[str, str]]:
    """Each table case's name and cell."""
    found = []
    for k, (name, _, _) in enumerate(TABLE_RULES):
        row = TABLE_TOP if k < 2 else TABLE_TOP + 1
        column = COLUMN + (k % 2)
        found.append((name, f"{openpyxl.utils.get_column_letter(column)}{row}"))
    return found


def cells() -> list[tuple[str, str, str]]:
    """(group, case, cell) for every case."""
    plain = [(c.group, c.name, f"B{row_of(c)}") for c in CASES]
    return plain + [("table", name, cell) for name, cell in table_cells()]


def _dxf(rule: R) -> DifferentialStyle:
    numfmt = (
        NumberFormat(numFmtId=200, formatCode=rule.number_format) if rule.number_format else None
    )
    return DifferentialStyle(
        font=rule.font, fill=rule.fill, numFmt=numfmt, alignment=rule.alignment, border=rule.border
    )


def _add(ws: Any, cell: str, rules: tuple[R, ...]) -> None:
    for rule in rules:
        ws.conditional_formatting.add(
            cell,
            Rule(
                type="expression",
                formula=["TRUE" if rule.true else "FALSE"],
                dxf=_dxf(rule),
                stopIfTrue=rule.stop or None,
            ),
        )


def fill(ws: Any) -> None:
    """Write every case into ``ws``."""
    ws.title = SHEET
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    for case in CASES:
        cell = ws.cell(row_of(case), COLUMN, case.value)
        for key, value in (case.own or {}).items():
            setattr(cell, key, value)
        _add(ws, cell.coordinate, case.rules)
    for (_, value, _), (_, cell) in zip(TABLE_RULES, table_cells(), strict=True):
        ws[cell] = value
    first, last = table_cells()[0][1], table_cells()[-1][1]
    table = Table(displayName="Stack", ref=f"{first}:{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    for (_, _, rules), (_, cell) in zip(TABLE_RULES, table_cells(), strict=True):
        _add(ws, cell, rules)


def build(path: Path) -> Path:
    wb = openpyxl.Workbook()
    fill(wb.active)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    _unbold(path)
    return path


def _unbold(path: Path) -> None:
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/styles.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                dxfs = re.search(r"<dxfs.*?</dxfs>", text, re.S)
                if dxfs is None or '<condense val="1" />' not in dxfs.group(0):
                    raise ValueError("no un-bold format to rewrite")
                fixed = dxfs.group(0).replace('<condense val="1" />', '<b val="0" />')
                data = text.replace(dxfs.group(0), fixed).encode("utf-8")
            archive.writestr(info, data)


def run() -> None:
    """Open the workbook alone and read every case cell's display format (needs Excel)."""
    from capture.screen.run import write_tsv
    from capture.screen.session import CONTAINER, ExcelSession, environment

    edition = os.environ.get("EXCEL_EDITION")
    if not edition:
        raise SystemExit("state the Excel edition (Excel > About Excel) in EXCEL_EDITION")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    (CONTAINER / "sheetmosaic-capture").mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "sheetmosaic-capture" / f"cf_stacking_{os.getpid()}.xlsx"
    found = environment(edition)
    session = ExcelSession(path, evidence=BUILD_DIR / "excel_timeouts")
    try:
        build(path)
        with session:
            rows = session.read_cells([cell for _, _, cell in cells()])
    finally:
        path.unlink(missing_ok=True)
    found["suite"] = "cf_stacking"
    found["workbooks_open_after"] = session.open_after or "unknown"
    write_tsv(BUILD_DIR / "formats.tsv", found, rows)
    write()


def records(found: dict[tuple[str, str], str]) -> list[dict[str, str]]:
    out = []
    for group, name, cell in cells():
        if (cell, "display.fill") not in found:
            raise ValueError(f"no display read for {cell} ({name})")
        record = {"group": group, "case": name, "cell": cell}
        record.update({key: found.get((cell, f"display.{key}"), "") for key in READS})
        record["text"] = found.get((cell, "geometry.text"), "")
        out.append(record)
    return out


def write(formats: Path | None = None, output: Path = OUTPUT) -> None:
    """Write ``cf_stacking.tsv`` from a run's ``formats.tsv`` (no Excel)."""
    from capture.cf_rules import reads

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
    output.parent.mkdir(parents=True, exist_ok=True)
    columns = list(COLUMNS) + sorted({k for r in found for k in r} - set(COLUMNS))
    with output.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n")
        out.write(
            "# group, case: the case (CASES and TABLE_RULES in capture/cf_stacking.py); cell: its "
            "cell; the display format's properties as Excel names them, colors as r,g,b; text: "
            "the text the cell shows; border_*: Windows only\n"
        )
        out.write("# suite: cf_stacking\n" + "\t".join(columns) + "\n")
        for record in found:
            out.write("\t".join(record.get(c, "") for c in columns) + "\n")
    print(f"{len(found)} cases written to {output}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        print(f"{len(cells())} cases in {build(args.folder)}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
