"""Capture where Excel draws text in the faces of the fitting rule (ARCHITECTURE.md §7.3).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.fit_text run
    uv run --group capture python -m capture.fit_text read     # the saved capture again
    uv run --group capture python -m capture.fit_text build PATH

One window at zoom 100, with the default markers B2 and J20, measured as ``text_style``
measures its groups (its columns, group ``fit``). Three blocks of a modern sheet, in columns C (22
characters) to G (11 each):

- rows 4 to 9, a budget table in Aptos Narrow: a 14 pt bold title merged and centered across
  C4:G4, a bold header row (labels left in C, right in D to G) and four rows of a label and
  numbers under ``#,##0.00``, the totals bold;
- rows 11 to 13, notes in Times New Roman 12 wrapped in C, aligned top, and a status in D;
- rows 15 to 18, Calibri text with accents, Greek letters, a dash and a number, in C.

Measured: each one-line cell's ink box and baseline; each wrapped cell's lines and each line's
ink. The Windows window comes from the capture job group ``fit_text``
(``tests/captures/windows/fit_text.tsv``); this module writes ``tests/captures/fit_text.tsv``.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

from openpyxl.styles import Alignment, Font

from capture import cli, text_style
from capture.text_style import Case

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "fit_text"
OUTPUT = ROOT / "tests" / "captures" / "fit_text.tsv"
GROUP = "fit"
ZOOM = 100
ROWS = (
    ("Research and development", 1234.5, 1310.25, 1408.0),
    ("Sales and marketing", 987.25, 1002.5, 1150.75),
    ("General and administrative", 456.0, 470.5, 468.25),
    ("Customer success", 312.75, 330.0, 351.5),
)
NOTES = (
    ("Revenue grew in every region, led by renewals in the third quarter.", "Approved"),
    ("Hiring slowed after March; two open roles were filled in Q3.", "Pending"),
    ("Figures are unaudited and may change before the annual report.", "Draft"),
)
CALIBRI = (
    "Caf\u00e9 cr\u00e8me \u2014 r\u00e9sum\u00e9",
    "\u03a9mega and \u0394elta values",
    "Stra\u00dfe na\u00efve fa\u00e7ade",
    "1,234,567.89",
)
ONE_LINE = ("ink", "rules")
WRAPPED = ("lines", "line_inks")


def fill(ws: Any) -> list[Case]:
    """Lay the three blocks out on a worksheet; their cases."""
    found: list[Case] = []

    def aptos(**style: Any) -> Font:
        return Font(name="Aptos Narrow", **{"size": 11, **style})

    ws.column_dimensions["C"].width = 22
    for letter in "DEFG":
        ws.column_dimensions[letter].width = 11
    ws.merge_cells("C4:G4")
    ws["C4"] = "Quarterly budget 2026 (thousands)"
    ws["C4"].font = aptos(bold=True, size=14)
    ws["C4"].alignment = Alignment(horizontal="center")
    found.append(Case(GROUP, "title Aptos Narrow 14 bold centered", "C4", ONE_LINE, last="G4"))
    for column, text in zip("CDEFG", ("Department", "Q1", "Q2", "Q3", "Total"), strict=True):
        cell = ws[f"{column}5"]
        cell.value, cell.font = text, aptos(bold=True)
        if column != "C":
            cell.alignment = Alignment(horizontal="right")
        found.append(Case(GROUP, f"header {text} Aptos Narrow bold", cell.coordinate, ONE_LINE))
    for row, (label, *values) in enumerate(ROWS, 6):
        ws[f"C{row}"], ws[f"C{row}"].font = label, aptos()
        found.append(Case(GROUP, f"label {label} Aptos Narrow", f"C{row}", ONE_LINE))
        for column, value in zip("DEF", values, strict=True):
            cell = ws[f"{column}{row}"]
            cell.value, cell.number_format, cell.font = value, "#,##0.00", aptos()
            found.append(Case(GROUP, f"number {value} Aptos Narrow", cell.coordinate, ONE_LINE))
        total = ws[f"G{row}"]
        total.value, total.number_format, total.font = sum(values), "#,##0.00", aptos(bold=True)
        label = f"total {sum(values)} Aptos Narrow bold"
        found.append(Case(GROUP, label, total.coordinate, ONE_LINE))
    for row, (note, status) in enumerate(NOTES, 11):
        cell = ws[f"C{row}"]
        cell.value, cell.font = note, Font(name="Times New Roman", size=12)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        label = f"note {row} Times New Roman 12 wrapped"
        found.append(Case(GROUP, label, cell.coordinate, WRAPPED))
        ws[f"D{row}"], ws[f"D{row}"].font = status, Font(name="Times New Roman", size=12)
        found.append(Case(GROUP, f"status {status} Times New Roman 12", f"D{row}", ONE_LINE))
    for row, text in enumerate(CALIBRI, 15):
        ws[f"C{row}"] = text
        found.append(Case(GROUP, f"Calibri {text}", f"C{row}", ONE_LINE))
    return found


text_style.FILLS[GROUP] = fill
text_style.ZOOMS[GROUP] = (ZOOM,)


def build(path: Path) -> list[Case]:
    """Write the sheet, with the two markers as the run adds them, to ``path``; its cases."""
    import openpyxl
    from openpyxl.styles import PatternFill

    wb = openpyxl.Workbook()
    found = fill(wb.active)
    for marker in ("B2", "J20"):
        wb.active[marker].fill = PatternFill("solid", fgColor="FFFF00FF")
    wb.save(path)
    return found


def run() -> None:
    """Capture the window at zoom 100, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=text_style._cells(text_style.cases(GROUP)),
        out=BUILD_DIR,
        zooms=(ZOOM,),
        name="fit_text",
    )
    write()


def write(source: Path = BUILD_DIR, output: Path = OUTPUT) -> None:
    """Measure the saved capture in ``source`` again (no Excel) and write ``output``."""
    from capture.screen.run import header, load

    first = header(source)
    records = [r for cap in load(source) for r in text_style.group_records(cap, GROUP)]
    with open(output, "w", encoding="utf-8") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after", "zooms"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: fit_text\n" + "\t".join(text_style.COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in text_style.COLUMNS) + "\n")
    print(f"{len(records)} rows written to {output}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        print(f"{len(build(args.folder / 'fit_text.xlsx'))} cases in {args.folder}")
    elif args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
