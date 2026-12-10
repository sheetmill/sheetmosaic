"""Capture the rows Excel fits to turned cells whose number format pads them, read from Excel.

    uv run --group capture python -m capture.turned_blanks build PATH  # the workbook only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.turned_blanks run
    uv run --group capture python -m capture.turned_blanks read  # the saved answer again

A row of text turned 90 degrees is as tall as autofit makes the text wide (``ARCHITECTURE.md``
§4.17). A number format's padding has two widths: in the cell the blank of a ``?`` and the room
``_(`` leaves are spaces, or as wide as the character named, and autofit may count them
otherwise. This suite asks which a turned row counts: zeros and numbers under the accounting
formats, numbers under formats with ``?`` before and after the point and in fractions, and the
same digits written out as controls; at 90 and -90 degrees, and at 45. Texts holding a tab, a line
feed and a carriage return, without wrapping, ask what each adds to the row. Courier New is a
control of its own: its space is as wide as its digits.

One workbook with openpyxl's default styles (Normal Calibri 11, no ``customHeight``), one case a
row in column A from row 1, no stored height, so Excel fits each row on opening. The same
``row_height_more.applescript`` as ``row_height_fitted`` reads each row's height and the font
Excel applied. ``run`` saves Excel's answer to ``capture/build/turned_blanks/answer.tsv``;
``read`` writes ``tests/captures/turned_blanks.tsv`` from it again. No screenshot, no clipboard.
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
from capture import row_height_fitted as fitted

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "turned_blanks.tsv"
BUILD_DIR = ROOT / "capture" / "build" / "turned_blanks"
ANSWER = BUILD_DIR / "answer.tsv"
CONTAINER_DIR = fitted.CONTAINER_DIR.parent / "turned_blanks"
SCRIPT = fitted.SCRIPT
WORKBOOK = "turned_blanks.xlsx"
COLUMNS = ("name", "row", "rotation", "font", "applied", "height", "format", "value")

FORMATS = {
    "accounting 41": '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
    "accounting 42": '_($* #,##0_);_($* \\(#,##0\\);_($* "-"_);_(@_)',
    "accounting 43": '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
    "accounting 44": '_($* #,##0.00_);_($* \\(#,##0.00\\);_($* "-"??_);_(@_)',
    "dash blanks": '0;-0;"-"????',
    "decimals": "0.????",
    "whole": "????0",
    "thousands": "?,???,??0",
    "fraction": "# ?/?",
    "fraction two": "# ??/??",
    "fraction 16": "# ??/16",
    "pad wide": "0_W_W",
    "pad narrow": "0_i_i",
    "plain": "0.00",
    "text": "@",
}
VALUES: tuple[tuple[str, float | str], ...] = (
    *((f"accounting {n}", v) for n in (41, 42, 43, 44) for v in (0, 1234.5, -1234.5, "abc")),
    ("dash blanks", 0),
    ("decimals", 5),
    ("decimals", 5.25),
    ("decimals", 5.1234),
    ("whole", 5),
    ("whole", 12345),
    ("thousands", 5),
    ("thousands", 1234567),
    ("fraction", 5),
    ("fraction", 5.5),
    ("fraction two", 5),
    ("fraction two", 5.5),
    ("fraction 16", 5),
    ("pad wide", 5),
    ("pad narrow", 5),
    ("plain", 5),
    ("plain", 1234.5),
)
TEXTS = ("firstsecond", "first\nsecond", "first\tsecond", "first_x000D_second", "a\n\n\n\nb",
         "a\t\t\t\tb", "a_x000D__x000D__x000D__x000D_b", "ab")  # fmt: skip
"""Four of one kind make a small width show; the joined texts are the controls."""
FONTS = (("Calibri", 11), ("Calibri", 20), ("Arial", 11), ("Verdana", 11), ("Courier New", 11))


@dataclass(frozen=True)
class Case:
    """One row: a value under a number format, in a font, turned ``rotation`` degrees."""

    rotation: int
    face: str
    size: int
    kind: str
    value: float | str

    @property
    def name(self) -> str:
        return f"{self.rotation} {self.face} {self.size} {self.kind} {escaped(self.value)}"


def escaped(value: float | str) -> str:
    """``value`` on one line: a tab and a line feed in the file's ``_xHHHH_`` form."""
    return str(value).replace("\t", "_x0009_").replace("\n", "_x000A_")


def _cases() -> list[Case]:
    every = (*VALUES, *(("text", text) for text in TEXTS))
    found = [Case(90, face, size, *value) for face, size in FONTS for value in every]
    for rotation, face, size in ((-90, "Calibri", 11), (45, "Calibri", 11), (45, "Arial", 11)):
        found += [Case(rotation, face, size, *value) for value in every]
    return found


CASES = _cases()


def build(folder: Path = CONTAINER_DIR) -> Path:
    """Write the workbook into ``folder``; return its path."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "turned"
    for row, case in enumerate(CASES, 1):
        cell = ws.cell(row, 1, case.value)
        cell.number_format = FORMATS[case.kind]
        cell.font = Font(name=case.face, size=case.size)
        cell.alignment = Alignment(textRotation=fitted.stored_rotation(case.rotation))
    path = folder / WORKBOOK
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def run() -> None:
    """Build, have Excel read the rows (needs Excel), save its answer, write the TSV."""
    from capture.edition import excel_description

    rows = ",".join(str(row) for row in range(1, len(CASES) + 1))
    try:
        result = subprocess.run(
            ["osascript", str(SCRIPT), str(build()), rows],
            capture_output=True,
            text=True,
            check=False,
            timeout=900,  # kills osascript, which ignores SIGTERM while it waits on Excel
        )
    except subprocess.TimeoutExpired:
        sys.exit("osascript did not answer in 15 minutes; check Excel before another run")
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
    if len(body) != len(CASES):
        raise ValueError(f"expected {len(CASES)} lines from Excel, got {len(body)}")
    found = []
    for row, (case, line) in enumerate(zip(CASES, body, strict=True), 1):
        name, answered, applied_name, applied_size, height = line.split("\t")
        if (name, int(answered)) != (WORKBOOK, row):
            raise ValueError(f"Excel answered for {name} row {answered}, expected {case.name}")
        found.append(
            {
                "name": case.name,
                "row": str(row),
                "rotation": str(case.rotation),
                "font": f"{case.face} {case.size}",
                "applied": f"{applied_name} {fitted._number(applied_size)}",
                "height": fitted._number(height),
                "format": FORMATS[case.kind],
                "value": escaped(case.value),
            }
        )
    return head, found


def write_records(head_lines: list[str], found: list[dict[str, str]], output: Path) -> None:
    """Write ``found`` under ``head_lines`` and the column names."""
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8", newline="\n") as out:
        out.write("".join(f"{line}\n" for line in head_lines))
        out.write("\t".join(COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record[c] for c in COLUMNS) + "\n")
    print(f"{len(found)} rows written to {output}")


def write(answer: Path = ANSWER, output: Path = OUTPUT) -> None:
    """Write ``turned_blanks.tsv`` from Excel's saved answer (no Excel)."""
    if not answer.exists():
        sys.exit(f"not captured yet: no {answer}")
    head, found = records(answer.read_text(encoding="utf-8"))
    excel = next((h[len("# excel: ") :] for h in head if h.startswith("# excel: ")), "unknown")
    date = next((h[len("# captured: ") :] for h in head if h.startswith("# captured: ")), "")
    write_records(
        [
            f"# suite: turned_blanks (capture.turned_blanks); {excel}",
            "# openpyxl's default styles (Normal Calibri 11, no customHeight); one case a row in "
            "column A, fitted by Excel on opening",
            f"# captured: {date}; method: row height (AppleScript)",
            "# name: the case (CASES in capture/turned_blanks.py); rotation: degrees; font: the "
            "cell's; applied: the font Excel applied to column A; height: the row's height in "
            "points; value: as stored, a tab and a line feed as _x0009_ and _x000A_",
        ],
        found,
        output,
    )


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        print(f"{build(args.folder)}: {len(CASES)} rows")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
