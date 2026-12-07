"""Capture the rows Excel fits to turned text and to styled text, read from Excel.

    uv run --group capture python -m capture.row_height_fitted build PATH  # the workbooks only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.row_height_fitted run
    uv run --group capture python -m capture.row_height_fitted read  # the saved answer again

Like ``row_height_more`` it reads what Excel reports, not the screen: the same
``row_height_more.applescript`` opens each workbook, reads ``row height`` and the font Excel
applied in column A of each row named, and closes it without saving. Every workbook has
openpyxl's default styles (Normal Calibri 11, ``<sheetFormatPr baseColWidth="8"
defaultRowHeight="15">``, no ``customHeight``), so Excel fits each listed row to its cells. One
case a row, from row 1, in column A; no row has a stored height. Groups, a workbook each:

- ``turned`` (``ARCHITECTURE.md`` §4.17, fitted rows): text at an angle in Calibri regular.
  Three texts ("Rot", "Rotated text here", "Rotated text here, and more of it") at 90 degrees
  at every size from 9 to 36 points; runs of one glyph (``o``, ``m``, ``i``, 1 to 40 of them) at
  90 degrees at 11, 14 and 20; the three texts at 88, 89 and -90 degrees at 20; and short runs
  (``o`` 1, 2, 4 and ``i`` 3) at 16 to 36. They settle the 90-degree rule's pad at every size,
  -90 degrees and the edge at 88 and 89.
- ``styled`` (§4.7, §4.16): "HHH" in Calibri at every half size from 6 to 40 and every size from
  41 to 72; superscript, subscript, a single accounting underline, and a superscript cell beside
  a subscript one (column B), at 6 to 40; and Arial, Times New Roman, Courier New and Aptos Narrow
  at 6 to 40. They settle the row a font fits at any size and the row superscript and subscript
  text fits.
- ``scripts`` (§4.13): superscript, subscript and both (as in ``styled``) at every half size from
  6.5 to 39.5: whether a half size fits the row of the whole size above it. ``PREDICTIONS``,
  written before the run, holds for each case that row (``styled``'s captured row at the next
  whole size) and the row sheetmosaic gave before.

``run`` saves Excel's answer, with the Excel it came from, to ``capture/build/row_height_fitted/
answer.tsv``; ``read`` writes ``tests/captures/row_height_fitted.tsv`` from it again, one record
per row. No screenshot, no clipboard, no marker colors.
"""

from __future__ import annotations

import datetime as dt
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "row_height_fitted.tsv"
BUILD_DIR = ROOT / "capture" / "build" / "row_height_fitted"
ANSWER = BUILD_DIR / "answer.tsv"
CONTAINER_DIR = (
    Path.home()
    / "Library"
    / "Containers"
    / "com.microsoft.Excel"
    / "Data"
    / "Documents"
    / "sheetmosaic"
    / "row_height_fitted"
)
SCRIPT = Path(__file__).with_name("row_height_more.applescript")
GROUPS = ("turned", "styled", "scripts")
TEXTS = {
    "short": "Rot",
    "medium": "Rotated text here",
    "long": "Rotated text here, and more of it",
}
STYLED = "HHH"
FACES = ("Arial", "Times New Roman", "Courier New", "Aptos Narrow")
COLUMNS = ("group", "name", "row", "rotation", "size", "applied", "height", "text")


@dataclass(frozen=True)
class Case:
    """One row read: its group (workbook), name, text and the cell's font and angle."""

    group: str
    name: str
    text: str
    size: float
    face: str = "Calibri"
    rotation: int = 0  # degrees, -90 to 90
    vert_align: str | None = None
    underline: str | None = None
    beside: str | None = None  # column B's vertical alignment, for a superscript beside a subscript


def _turned() -> list[Case]:
    found = []
    for size in range(9, 37):
        for kind, text in TEXTS.items():
            found.append(Case("turned", f"90 {kind} {size}", text, size, rotation=90))
    for size in (11, 14, 20):
        found.extend(
            Case("turned", f"90 {glyph}x{n} {size}", glyph * n, size, rotation=90)
            for glyph in "omi"
            for n in range(1, 41)
        )
    for size in range(16, 37):
        if size == 20:
            continue  # among the runs above
        for glyph, n in (("o", 1), ("o", 2), ("o", 4), ("i", 3)):
            found.append(Case("turned", f"90 {glyph}x{n} {size}", glyph * n, size, rotation=90))
    for angle in (88, 89, -90):
        for kind, text in TEXTS.items():
            found.append(Case("turned", f"{angle} {kind} 20", text, 20, rotation=angle))
    return found


def _styled() -> list[Case]:
    sizes = [s / 2 for s in range(12, 81)] + list(range(41, 73))
    found = [Case("styled", f"plain {size:g}", STYLED, size) for size in sizes]
    for size in range(6, 41):
        found += [
            Case("styled", f"superscript {size}", STYLED, size, vert_align="superscript"),
            Case("styled", f"subscript {size}", STYLED, size, vert_align="subscript"),
            Case(
                "styled",
                f"both {size}",
                STYLED,
                size,
                vert_align="superscript",
                beside="subscript",
            ),
            Case(
                "styled",
                f"singleAccounting {size}",
                STYLED,
                size,
                underline="singleAccounting",
            ),
        ]
        for face in FACES:
            found.append(Case("styled", f"{face} {size}", STYLED, size, face=face))
    return found


def _scripts() -> list[Case]:
    found = []
    for size in (s + 0.5 for s in range(6, 40)):
        found += [
            Case("scripts", f"superscript {size:g}", STYLED, size, vert_align="superscript"),
            Case("scripts", f"subscript {size:g}", STYLED, size, vert_align="subscript"),
            Case(
                "scripts",
                f"both {size:g}",
                STYLED,
                size,
                vert_align="superscript",
                beside="subscript",
            ),
        ]
    return found


CASES = _turned() + _styled() + _scripts()


# fmt: off
PREDICTIONS: dict[str, dict[str, float]] = {
    "superscript 6.5": {"next whole size": 15, "sheetmosaic before": 15},
    "subscript 6.5": {"next whole size": 15, "sheetmosaic before": 15},
    "both 6.5": {"next whole size": 15, "sheetmosaic before": 15},
    "superscript 7.5": {"next whole size": 15, "sheetmosaic before": 15},
    "subscript 7.5": {"next whole size": 15, "sheetmosaic before": 15},
    "both 7.5": {"next whole size": 15, "sheetmosaic before": 15},
    "superscript 8.5": {"next whole size": 15, "sheetmosaic before": 15},
    "subscript 8.5": {"next whole size": 15, "sheetmosaic before": 15},
    "both 8.5": {"next whole size": 15, "sheetmosaic before": 15},
    "superscript 9.5": {"next whole size": 16, "sheetmosaic before": 16},
    "subscript 9.5": {"next whole size": 16, "sheetmosaic before": 16},
    "both 9.5": {"next whole size": 17, "sheetmosaic before": 17},
    "superscript 10.5": {"next whole size": 17, "sheetmosaic before": 17},
    "subscript 10.5": {"next whole size": 17, "sheetmosaic before": 17},
    "both 10.5": {"next whole size": 18, "sheetmosaic before": 18},
    "superscript 11.5": {"next whole size": 19, "sheetmosaic before": 18},
    "subscript 11.5": {"next whole size": 18, "sheetmosaic before": 18},
    "both 11.5": {"next whole size": 20, "sheetmosaic before": 19},
    "superscript 12.5": {"next whole size": 20, "sheetmosaic before": 19},
    "subscript 12.5": {"next whole size": 19, "sheetmosaic before": 19},
    "both 12.5": {"next whole size": 21, "sheetmosaic before": 20},
    "superscript 13.5": {"next whole size": 22, "sheetmosaic before": 22},
    "subscript 13.5": {"next whole size": 19, "sheetmosaic before": 22},
    "both 13.5": {"next whole size": 22, "sheetmosaic before": 24},
    "superscript 14.5": {"next whole size": 23, "sheetmosaic before": 23},
    "subscript 14.5": {"next whole size": 24, "sheetmosaic before": 23},
    "both 14.5": {"next whole size": 25, "sheetmosaic before": 25},
    "superscript 15.5": {"next whole size": 24, "sheetmosaic before": 24},
    "subscript 15.5": {"next whole size": 25, "sheetmosaic before": 24},
    "both 15.5": {"next whole size": 26, "sheetmosaic before": 26},
    "superscript 16.5": {"next whole size": 25, "sheetmosaic before": 27},
    "subscript 16.5": {"next whole size": 25, "sheetmosaic before": 27},
    "both 16.5": {"next whole size": 26, "sheetmosaic before": 29},
    "superscript 17.5": {"next whole size": 27, "sheetmosaic before": 28},
    "subscript 17.5": {"next whole size": 26, "sheetmosaic before": 28},
    "both 17.5": {"next whole size": 28, "sheetmosaic before": 30},
    "superscript 18.5": {"next whole size": 28, "sheetmosaic before": 29},
    "subscript 18.5": {"next whole size": 27, "sheetmosaic before": 29},
    "both 18.5": {"next whole size": 29, "sheetmosaic before": 31},
    "superscript 19.5": {"next whole size": 29, "sheetmosaic before": 31},
    "subscript 19.5": {"next whole size": 30, "sheetmosaic before": 31},
    "both 19.5": {"next whole size": 31, "sheetmosaic before": 33},
    "superscript 20.5": {"next whole size": 31, "sheetmosaic before": 33},
    "subscript 20.5": {"next whole size": 32, "sheetmosaic before": 33},
    "both 20.5": {"next whole size": 33, "sheetmosaic before": 35},
    "superscript 21.5": {"next whole size": 33, "sheetmosaic before": 34},
    "subscript 21.5": {"next whole size": 33, "sheetmosaic before": 34},
    "both 21.5": {"next whole size": 35, "sheetmosaic before": 36},
    "superscript 22.5": {"next whole size": 33, "sheetmosaic before": 36},
    "subscript 22.5": {"next whole size": 34, "sheetmosaic before": 36},
    "both 22.5": {"next whole size": 35, "sheetmosaic before": 39},
    "superscript 23.5": {"next whole size": 35, "sheetmosaic before": 37},
    "subscript 23.5": {"next whole size": 35, "sheetmosaic before": 37},
    "both 23.5": {"next whole size": 37, "sheetmosaic before": 40},
    "superscript 24.5": {"next whole size": 37, "sheetmosaic before": 39},
    "subscript 24.5": {"next whole size": 39, "sheetmosaic before": 39},
    "both 24.5": {"next whole size": 40, "sheetmosaic before": 42},
    "superscript 25.5": {"next whole size": 38, "sheetmosaic before": 40},
    "subscript 25.5": {"next whole size": 40, "sheetmosaic before": 40},
    "both 25.5": {"next whole size": 41, "sheetmosaic before": 43},
    "superscript 26.5": {"next whole size": 39, "sheetmosaic before": 42},
    "subscript 26.5": {"next whole size": 41, "sheetmosaic before": 42},
    "both 26.5": {"next whole size": 42, "sheetmosaic before": 46},
    "superscript 27.5": {"next whole size": 42, "sheetmosaic before": 44},
    "subscript 27.5": {"next whole size": 41, "sheetmosaic before": 44},
    "both 27.5": {"next whole size": 44, "sheetmosaic before": 48},
    "superscript 28.5": {"next whole size": 42, "sheetmosaic before": 45},
    "subscript 28.5": {"next whole size": 42, "sheetmosaic before": 45},
    "both 28.5": {"next whole size": 44, "sheetmosaic before": 49},
    "superscript 29.5": {"next whole size": 44, "sheetmosaic before": 47},
    "subscript 29.5": {"next whole size": 45, "sheetmosaic before": 47},
    "both 29.5": {"next whole size": 47, "sheetmosaic before": 51},
    "superscript 30.5": {"next whole size": 45, "sheetmosaic before": 48},
    "subscript 30.5": {"next whole size": 48, "sheetmosaic before": 48},
    "both 30.5": {"next whole size": 49, "sheetmosaic before": 52},
    "superscript 31.5": {"next whole size": 48, "sheetmosaic before": 50},
    "subscript 31.5": {"next whole size": 48, "sheetmosaic before": 50},
    "both 31.5": {"next whole size": 51, "sheetmosaic before": 54},
    "superscript 32.5": {"next whole size": 49, "sheetmosaic before": 52},
    "subscript 32.5": {"next whole size": 49, "sheetmosaic before": 52},
    "both 32.5": {"next whole size": 52, "sheetmosaic before": 56},
    "superscript 33.5": {"next whole size": 51, "sheetmosaic before": 53},
    "subscript 33.5": {"next whole size": 50, "sheetmosaic before": 53},
    "both 33.5": {"next whole size": 54, "sheetmosaic before": 57},
    "superscript 34.5": {"next whole size": 51, "sheetmosaic before": 54},
    "subscript 34.5": {"next whole size": 53, "sheetmosaic before": 54},
    "both 34.5": {"next whole size": 55, "sheetmosaic before": 58},
    "superscript 35.5": {"next whole size": 54, "sheetmosaic before": 57},
    "subscript 35.5": {"next whole size": 53, "sheetmosaic before": 57},
    "both 35.5": {"next whole size": 57, "sheetmosaic before": 62},
    "superscript 36.5": {"next whole size": 55, "sheetmosaic before": 58},
    "subscript 36.5": {"next whole size": 56, "sheetmosaic before": 58},
    "both 36.5": {"next whole size": 59, "sheetmosaic before": 63},
    "superscript 37.5": {"next whole size": 56, "sheetmosaic before": 59},
    "subscript 37.5": {"next whole size": 57, "sheetmosaic before": 59},
    "both 37.5": {"next whole size": 60, "sheetmosaic before": 64},
    "superscript 38.5": {"next whole size": 57, "sheetmosaic before": 60},
    "subscript 38.5": {"next whole size": 58, "sheetmosaic before": 60},
    "both 38.5": {"next whole size": 61, "sheetmosaic before": 65},
    "superscript 39.5": {"next whole size": 60, "sheetmosaic before": 63},
    "subscript 39.5": {"next whole size": 60, "sheetmosaic before": 63},
    "both 39.5": {"next whole size": 64, "sheetmosaic before": 69},
}
# fmt: on
"""scripts: each case's row, written before the run, under each candidate."""


def stored_rotation(angle: int) -> int:
    """``textRotation`` as stored: 0 to 90 as is, -1 to -90 as 90 minus the angle."""
    return angle if angle >= 0 else 90 - angle


def workbook_name(group: str) -> str:
    return f"row_height_fitted_{group}.xlsx"


def rows(group: str) -> list[tuple[int, Case]]:
    """Each case of ``group`` with its row, from 1."""
    return list(enumerate((c for c in CASES if c.group == group), 1))


def build_one(group: str, folder: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = group
    for row, case in rows(group):
        cell = ws.cell(row, 1, case.text)
        if (case.face, case.size, case.vert_align, case.underline) != ("Calibri", 11, None, None):
            cell.font = Font(
                name=case.face, size=case.size, vertAlign=case.vert_align, underline=case.underline
            )
        if case.rotation:
            cell.alignment = Alignment(textRotation=stored_rotation(case.rotation))
        if case.beside:
            other = ws.cell(row, 2, case.text)
            other.font = Font(name=case.face, size=case.size, vertAlign=case.beside)
    path = folder / workbook_name(group)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def build(folder: Path = CONTAINER_DIR) -> list[Path]:
    """Write each group's workbook into ``folder``; return their paths in group order."""
    return [build_one(group, folder) for group in GROUPS]


def run() -> None:
    """Build, have Excel read the rows (needs Excel), save its answer, write the TSV."""
    from capture.edition import excel_description

    arguments = []
    for group, path in zip(GROUPS, build(), strict=True):
        arguments += [str(path), ",".join(str(row) for row, _ in rows(group))]
    try:
        result = subprocess.run(
            ["osascript", str(SCRIPT), *arguments],
            capture_output=True,
            text=True,
            check=False,
            timeout=1200,  # kills osascript, which ignores SIGTERM while it waits on Excel
        )
    except subprocess.TimeoutExpired:
        sys.exit("osascript did not answer in 20 minutes; check Excel before another run")
    if result.returncode != 0:
        sys.exit(f"osascript failed: {result.stderr.strip()}")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    with ANSWER.open("w", encoding="utf-8", newline="\n") as out:
        out.write(f"# excel: {excel_description()}, en_US\n")
        out.write(f"# captured: {dt.date.today().isoformat()}\n")
        out.write(result.stdout.strip() + "\n")
    write()


def records(answer: str) -> tuple[list[str], list[dict[str, str]]]:
    """The header lines and the records of a saved answer, checked against ``CASES``.

    Each answer line is ``file name, row, applied font name, applied size, row height``, tab
    separated, in case order.
    """
    lines = answer.strip().split("\n")
    head = [line for line in lines if line.startswith("# ")]
    body = [line for line in lines if line and not line.startswith("# ")]
    expected = [(group, row, case) for group in GROUPS for row, case in rows(group)]
    if len(body) != len(expected):
        raise ValueError(f"expected {len(expected)} lines from Excel, got {len(body)}")
    found = []
    for (group, row, case), line in zip(expected, body, strict=True):
        name, answered, applied_name, applied_size, height = line.split("\t")
        if (name, int(answered)) != (workbook_name(group), row):
            raise ValueError(f"Excel answered for {name} row {answered}, expected {case}")
        found.append(
            {
                "group": group,
                "name": case.name,
                "row": str(row),
                "rotation": str(case.rotation),
                "size": f"{case.size:g}",
                "applied": f"{applied_name} {_number(applied_size)}",
                "height": _number(height),
                "text": case.text,
            }
        )
    return head, found


def write(answer: Path = ANSWER, output: Path = OUTPUT) -> None:
    """Write ``row_height_fitted.tsv`` from Excel's saved answer (no Excel)."""
    if not answer.exists():
        sys.exit(f"not captured yet: no {answer}")
    head, found = records(answer.read_text(encoding="utf-8"))
    excel = next((h[len("# excel: ") :] for h in head if h.startswith("# excel: ")), "unknown")
    date = next((h[len("# captured: ") :] for h in head if h.startswith("# captured: ")), "")
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8", newline="\n") as out:
        out.write(f"# suite: row_height_fitted (capture.row_height_fitted); {excel}\n")
        out.write(
            "# a workbook per group, openpyxl's default styles (Normal Calibri 11, no "
            "customHeight); one case a row in column A, fitted by Excel on opening\n"
        )
        out.write(f"# captured: {date}; method: row height (AppleScript)\n")
        out.write(
            "# name: the case (CASES in capture/row_height_fitted.py); rotation: degrees; size: "
            "the cell's font size; applied: the font Excel applied to column A; height: the "
            "row's height in points\n"
        )
        out.write("\t".join(COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record[c] for c in COLUMNS) + "\n")
    print(f"{len(found)} rows written to {output}")


def _number(text: str) -> str:
    """``15.0`` as ``15``; other text unchanged."""
    try:
        value = float(text)
    except ValueError:
        return text
    return repr(int(value)) if value.is_integer() else repr(value)


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        paths = build(args.folder)
        print(f"{len(paths)} workbooks, {len(CASES)} rows in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
