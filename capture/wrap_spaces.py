"""Capture whether the space at a line's break counts when Excel fits a wrapped row on opening.

    uv run --group capture python -m capture.wrap_spaces build PATH  # the workbooks only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.wrap_spaces run
    uv run --group capture python -m capture.wrap_spaces read  # the saved answer again

A row is fitted to a second wrap by autofit's measure (``ARCHITECTURE.md`` §4.7). ``wrap_band``
and ``wrap_steps`` end each text with the line in question, so no space follows it. Here a third
word does: the first two are ``target`` units wide, from the column less 14 to the column less 3,
and the third fits a line of its own but none with the second. The row holds two lines where the
first two words stay together and three where the space after them does not fit. The variants:

- ``wrap``: wrapped; ``shrink``: wrapped, with shrink to fit set too;
- ``indent``: wrapped, left-aligned with one indent;
- ``justify``: justified, without the wrap flag;
- ``distributed``: distributed, without it; ``both``: distributed with one indent, at both ends.

The targets of an indented variant are taken from the column less its indents (9 pixels on Excel
for Windows and 6 points on Excel for Mac each, §4.6). Two workbooks give the column no width:
Excel for Windows lays a default column out in whole multiples of 8 pixels (61 pixels as 64 under
Calibri 11), and these ask which of the two its rows are fitted to. A last one (``w_again``) holds
the two texts of ``text_style`` whose rows that suite's job gives a line more (:data:`AGAIN`), in a
workbook of their own. One workbook per column (``COLUMN_LIST``), Calibri 11, one case a row in
column A from row 1, no ``customHeight``: Excel fits every row as it opens the workbook. It reads
what Excel reports, as ``wrap_band`` does, with the same AppleScript.

``run`` saves Excel's answer to ``capture/build/wrap_spaces/answer.tsv``; ``read`` writes
``tests/captures/wrap_spaces.tsv`` from it again.
"""

from __future__ import annotations

import datetime as dt
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font

from capture import cli, wrap_band, wrap_steps

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "wrap_spaces.tsv"
BUILD_DIR = ROOT / "capture" / "build" / "wrap_spaces"
ANSWER = BUILD_DIR / "answer.tsv"
CONTAINER_DIR = wrap_band.CONTAINER_DIR.parent / "wrap_spaces"
VARIANTS: dict[str, tuple[dict[str, Any], int]] = {
    "wrap": ({"wrap_text": True}, 0),
    "shrink": ({"wrap_text": True, "shrink_to_fit": True}, 0),
    "indent": ({"wrap_text": True, "horizontal": "left", "indent": 1}, 1),
    "justify": ({"horizontal": "justify"}, 0),
    "distributed": ({"horizontal": "distributed"}, 0),
    "both": ({"horizontal": "distributed", "indent": 1}, 2),
}
"""Each variant's alignment, and how many indents narrow its lines."""
SECOND, SECOND_IN_DEFAULT, THIRD = 20, 14, 12
"""The second word's width, in a default column too, and how much narrower than the lines the
third is."""


AGAIN = (
    ("shrink and wrap both set here", ("wrap", "shrink")),
    ("spilled text that is much wider than one column", ("wrap", "distributed", "both")),
)
"""Texts of ``text_style`` (``shrink`` E4, ``lone`` C4 to I4) and the variants they are asked in."""


@dataclass(frozen=True)
class Column:
    """One workbook: column A ``size`` units wide on ``platform``."""

    key: str
    size: int
    normal: tuple[str, int] = ("Calibri", 11)
    cell: tuple[str, int] = ("Calibri", 11)
    stated: bool = True
    """Whether the file gives the column its width; without it the column is a default one."""

    @property
    def variants(self) -> tuple[str, ...]:
        """The variants asked: a default column has no room for two indents."""
        return tuple(v for v in VARIANTS if self.stated or v != "both")

    @property
    def platform(self) -> str:
        return "windows" if self.key.startswith("w") else "mac"

    @property
    def unit(self) -> str:
        return "px" if self.platform == "windows" else "pt"

    @property
    def indent(self) -> int:
        return 9 if self.platform == "windows" else 6

    @property
    def workbook(self) -> str:
        return f"wrap_spaces_{self.key}.xlsx"


COLUMN_LIST = (
    Column("w091", 91),
    Column("w133", 133),
    Column("m090", 90),
    Column("m120", 120),
    Column("w_default", 64, stated=False),
    Column("m_default", 53, stated=False),
    Column("w_again", 64, stated=False),
)
"""Both platforms read every workbook."""


@dataclass(frozen=True)
class Case:
    """One row: three words, the first two ``target`` units wide with the space between."""

    column: Column
    variant: str
    target: int

    @property
    def name(self) -> str:
        return f"{self.column.key} {self.variant} {self.target}"

    @property
    def text(self) -> str:
        widths = wrap_band.unit_widths(self.column.platform, *self.column.cell)
        second = SECOND if self.column.stated else SECOND_IN_DEFAULT
        first = self.target - widths[" "] - second
        third = room(self.column, self.variant) - THIRD
        return " ".join(wrap_band._word(w, widths) for w in (first, second, third))


@dataclass(frozen=True)
class Again(Case):
    """One row: a text of ``text_style`` (``target`` is which), in a variant."""

    @property
    def text(self) -> str:
        return AGAIN[self.target][0]


def room(column: Column, variant: str) -> int:
    """The column less the variant's indents."""
    return column.size - VARIANTS[variant][1] * column.indent


def cases(column: Column) -> list[Case]:
    """The column's cases in row order."""
    if column.key == "w_again":
        return [Again(column, v, k) for k, (_, variants) in enumerate(AGAIN) for v in variants]
    return [
        Case(column, variant, room(column, variant) - less)
        for variant in column.variants
        for less in range(14, 2, -1)
    ]


def build_one(column: Column, folder: Path) -> Path:
    """Write the column's workbook into ``folder``; return its path."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "spaces"
    if column.stated:
        ws.column_dimensions["A"].width = column.size / (7 if column.platform == "windows" else 6)
    for row, case in enumerate(cases(column), 1):
        cell = ws.cell(row, 1, case.text)
        cell.font = Font(name=column.cell[0], sz=column.cell[1], family=2)
        cell.alignment = Alignment(**VARIANTS[case.variant][0])
    path = folder / column.workbook
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def build(folder: Path = CONTAINER_DIR) -> list[Path]:
    """Write every column's workbook into ``folder``; return their paths."""
    return [build_one(column, folder) for column in COLUMN_LIST]


def run() -> None:
    """Build, have Excel read the rows (needs Excel), save its answer, write the TSV."""
    from capture.edition import excel_description

    args = []
    for column, path in zip(COLUMN_LIST, build(), strict=True):
        args += [str(path), ",".join(str(r) for r in range(1, len(cases(column)) + 1))]
    try:
        result = subprocess.run(
            ["osascript", str(wrap_band.SCRIPT), *args],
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
    """The header lines and the records of a saved answer (``wrap_steps.records``)."""
    return wrap_steps.records(answer, COLUMN_LIST, cases)


def write(answer: Path = ANSWER, output: Path = OUTPUT) -> None:
    """Write ``wrap_spaces.tsv`` from Excel's saved answer (no Excel)."""
    if not answer.exists():
        sys.exit(f"not captured yet: no {answer}")
    head, found = records(answer.read_text(encoding="utf-8"))
    excel = next((h[len("# excel: ") :] for h in head if h.startswith("# excel: ")), "unknown")
    date = next((h[len("# captured: ") :] for h in head if h.startswith("# captured: ")), "")
    wrap_steps.write_records(
        [
            f"# suite: wrap_spaces (capture.wrap_spaces); {excel}",
            "# a workbook per column, no customHeight; one case a row in column A, fitted by "
            "Excel on opening",
            f"# captured: {date}; method: row height, column width and width (AppleScript)",
            "# name: the case (cases() in capture/wrap_spaces.py); target: the width of the "
            "first two of three words in unit by xlformat's whole advances on the column's "
            "platform; normal: the workbook's Normal font; applied: the font Excel names for "
            "column A; column_width: column A's width in characters and width in points, as "
            "Excel laid it out; height: the row's height in points",
        ],
        found,
        output,
    )


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        for path in build(args.folder):
            print(path)
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
