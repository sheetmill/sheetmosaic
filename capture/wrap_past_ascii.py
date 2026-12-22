"""Capture whether Excel fits a wrapped row by its whole line where a character lies outside ASCII.

    uv run --group capture python -m capture.wrap_past_ascii build PATH  # the workbooks only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.wrap_past_ascii run
    uv run --group capture python -m capture.wrap_past_ascii read  # the saved answer again

Excel fits a wrapped row by autofit's measure (``wrap_band``, ``ARCHITECTURE.md`` §4.7), which
gives a long line of ASCII text room past its advances and a line holding any other character
none. So a line ending in the years 1845 to 52 with an en dash is narrower, whole, than its own
beginning up to "1845": where the column lies between the two, does the row take one line (the
whole line fits) or two (its beginning does not)?

One workbook per column (``COLUMN_LIST``), one case a row in column A from row 1, wrapped, no
``customHeight``. A case is a ``variant`` at a ``target``, the line's autofit width by xlformat in
the platform's unit (whole pixels on Excel for Windows for a ``w`` column, whole points on Excel
for Mac for an ``m`` column), from the column less 14 to the column plus 2, those some text was
found for. Each text is words, then its variant's ending (``TAILS``):

- ``dash``: "1845", an en dash and "52";
- ``ellipsis``: "1845 or", an ellipsis in one character and a parenthesis;
- ``quote``: "1845" and a curly apostrophe, which is narrow: the line falls furthest short of its
  beginning;
- ``hyphen`` and ``apostrophe``: ``dash``'s and ``quote``'s texts with the ASCII character in the
  other's place, so that the line and its beginning are measured alike.

The last columns ask the same where whole points sum to less than the unrounded advances (Arial 8,
Times New Roman 12, Calibri 10 and 14), so that a row measured in them is the lower one, from the
column less 14 to the column plus 14: ``latin``, words of accented letters among plain ones
(``ACCENTED``), and ``dash``.

The ``target`` of a ``hyphen`` or ``apostrophe`` case is its twin's. The line of ``m_carlito dash
360`` is as wide as its column, and its first 72 characters are one point wider. By xlformat's
measure only lines on the Mac are narrower than their beginnings; on Windows none is. The faces
are Carlito 11 (which neither platform has, and Excel measures as another face), Times New Roman
11, Calibri 11 and Arial 10.

``run`` saves Excel's answer to ``capture/build/wrap_past_ascii/answer.tsv``; ``read`` writes
``tests/captures/wrap_past_ascii.tsv`` from it again.
"""

from __future__ import annotations

import datetime as dt
import random
import subprocess
import sys
from dataclasses import dataclass
from functools import cache
from pathlib import Path

import openpyxl
import xlformat
from openpyxl.styles import Alignment, Font
from openpyxl.utils.indexed_list import IndexedList

from capture import cli, wrap_band, wrap_steps

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "wrap_past_ascii.tsv"
BUILD_DIR = ROOT / "capture" / "build" / "wrap_past_ascii"
ANSWER = BUILD_DIR / "answer.tsv"
CONTAINER_DIR = wrap_band.CONTAINER_DIR.parent / "wrap_past_ascii"
TAILS = {
    "dash": " 1845\u201352",
    "ellipsis": " 1845 or \u2026)",
    "quote": " 1845\u2019",
    "hyphen": " 1845-52",
    "apostrophe": " 1845'",
}
"""How each variant's text ends, after its words."""
TWINS = {"hyphen": "dash", "apostrophe": "quote"}
"""The variants that take another's words."""
ACCENTED = "aàeéiíoónñuúcçlrst"
"""The letters of the variant ``latin``."""
LETTERS = "aceszvtrilonudhk"
BELOW, ABOVE = 14, 2
"""The targets: from the column less the first to the column plus the second."""


@dataclass(frozen=True)
class Column:
    """One workbook: column A ``chars`` characters wide, ``size`` units on ``platform``."""

    key: str
    size: int
    chars: float
    cell: tuple[str, int]
    normal: tuple[str, int] = ("Calibri", 11)
    variants: tuple[str, ...] = tuple(TAILS)
    above: int = ABOVE

    @property
    def platform(self) -> str:
        return "windows" if self.key.startswith("w") else "mac"

    @property
    def unit(self) -> str:
        return "px" if self.platform == "windows" else "pt"

    @property
    def workbook(self) -> str:
        return f"wrap_past_ascii_{self.key}.xlsx"

    @property
    def measured(self) -> xlformat.Font:
        """The cell's font as xlformat measures it: Carlito as the face Excel takes for it."""
        font = xlformat.Font(*self.cell)
        if self.cell[0] == "Carlito":
            return xlformat.fallback_font(font, platform=self.platform)
        return font


COLUMN_LIST = (
    Column("m_carlito", 360, 60, ("Carlito", 11), ("Carlito", 11)),
    Column("m_times", 360, 60, ("Times New Roman", 11)),
    Column("m_calibri", 240, 40, ("Calibri", 11)),
    Column("m_arial", 300, 50, ("Arial", 10)),
    Column("w_carlito", 480, 60, ("Carlito", 11), ("Carlito", 11)),
    Column("w_times", 420, 60, ("Times New Roman", 11)),
    Column("w_calibri", 280, 40, ("Calibri", 11)),
    Column("w_arial", 350, 50, ("Arial", 10)),
    *(
        Column(key, 300, 50, cell, ("Calibri", 11), ("latin", "dash"), 14)
        for key, cell in (
            ("m_arial8", ("Arial", 8)),
            ("m_times12", ("Times New Roman", 12)),
            ("m_calibri10", ("Calibri", 10)),
            ("m_calibri14", ("Calibri", 14)),
        )
    ),
)
"""Both platforms read every workbook. Carlito cells lie under a Carlito 11 Normal font."""


@dataclass(frozen=True)
class Case:
    """One row: ``variant``'s text, its line ``target`` units wide by autofit's measure."""

    column: Column
    variant: str
    target: int

    @property
    def name(self) -> str:
        return f"{self.column.key} {self.variant} {self.target}"

    @property
    def text(self) -> str:
        words = _words(self.column, TWINS.get(self.variant, self.variant))
        return words[self.target] + TAILS.get(self.variant, "")


def autofit(column: Column, text: str) -> float:
    """The autofit width of ``text`` in the column's cell font, in the platform's unit."""
    width = xlformat.autofit_width(
        text,
        column.measured,
        normal_font=normal_font(column),
        platform=column.platform,
    )
    return round(width * (4 / 3 if column.platform == "windows" else 1), 6)


def normal_font(column: Column) -> xlformat.Font:
    """The workbook's Normal font, as xlformat measures it."""
    font = xlformat.Font(*column.normal)
    if column.normal[0] == "Carlito":
        return xlformat.fallback_font(font, platform=column.platform)
    return font


@cache
def _words(column: Column, variant: str) -> dict[int, str]:
    """For each target, words of two to seven letters whose line with the variant's tail has it.

    Drawn at random from a fixed seed, so every build has the same texts. A width no text was
    found for is left out (a parity of the measure); the column's own width always is there.
    """
    tail, found = TAILS.get(variant, ""), {}
    draw = random.Random(f"{column.key} {variant}")
    exact = column.key == "m_carlito" and variant == "dash"
    for _ in range(3000):
        reach = column.size + column.above
        if column.above > ABOVE:  # texts over the whole range, not only at its end
            reach = draw.randint(column.size - BELOW, reach)
        if variant == "latin":
            text = " ".join(
                "".join(draw.choices(ACCENTED, k=draw.randint(2, 7))) for _ in range(20)
            )
        else:
            text = " ".join(draw.choice(LETTERS) * draw.randint(2, 7) for _ in range(16))
        fits, over = 1, len(text)  # the most of it that comes within reach of the column
        while over - fits > 1:
            middle = (fits + over) // 2
            wide = autofit(column, text[:middle] + tail) > reach
            fits, over = (fits, middle) if wide else (middle, over)
        text = text[:fits]
        width = autofit(column, text + tail)
        if text.endswith(" ") or width < column.size - BELOW or width != int(width):
            continue
        if exact and width == column.size:  # the case described above
            beginning = autofit(column, (text + tail)[:72])
            if len(text + tail) != 75 or beginning != column.size + 1:
                continue
        found.setdefault(int(width), text)
    if column.size not in found:
        raise ValueError(f"no words for {column.key} {variant}")
    return dict(sorted(found.items()))


def cases(column: Column) -> list[Case]:
    """The column's cases in row order."""
    return [
        Case(column, variant, w)
        for variant in column.variants
        for w in _words(column, TWINS.get(variant, variant))
    ]


def build_one(column: Column, folder: Path) -> Path:
    """Write the column's workbook into ``folder``; return its path."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "lines"
    if column.normal != ("Calibri", 11):
        normal = Font(name=column.normal[0], sz=column.normal[1])
        wb._fonts = IndexedList([normal])
        for style in wb._named_styles:
            if style.name == "Normal":
                style.font = normal
    ws.column_dimensions["A"].width = column.chars
    for row, case in enumerate(cases(column), 1):
        cell = ws.cell(row, 1, case.text)
        cell.font = Font(name=column.cell[0], sz=column.cell[1])
        cell.alignment = Alignment(wrap_text=True)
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
    """Write ``wrap_past_ascii.tsv`` from Excel's saved answer (no Excel)."""
    if not answer.exists():
        sys.exit(f"not captured yet: no {answer}")
    head, found = records(answer.read_text(encoding="utf-8"))
    excel = next((h[len("# excel: ") :] for h in head if h.startswith("# excel: ")), "unknown")
    date = next((h[len("# captured: ") :] for h in head if h.startswith("# captured: ")), "")
    wrap_steps.write_records(
        [
            f"# suite: wrap_past_ascii (capture.wrap_past_ascii); {excel}",
            "# a workbook per column, no customHeight; one case a row in column A, wrapped, "
            "fitted by Excel on opening",
            f"# captured: {date}; method: row height, column width and width (AppleScript)",
            "# name: the case (cases() in capture/wrap_past_ascii.py); target: the line's autofit "
            "width in unit by xlformat on the column's platform (a hyphen case's: its dash "
            "twin's); normal: the workbook's Normal font; applied: the font Excel names for "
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
