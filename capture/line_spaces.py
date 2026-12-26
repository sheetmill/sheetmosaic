"""Capture whether the space at a line's break counts in the lines Excel draws (§4.7).

    uv run --group capture python -m capture.line_spaces build FOLDER  # the workbook, no Excel
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.line_spaces run
    uv run --group capture python -m capture.line_spaces read  # the saved capture again

``wrap_spaces`` asks it of the rows Excel fits; here the rows are 62 points high, whatever their
text, and the lines are counted in the window at zoom 100. The texts are that suite's: two words
together the column less 8 to 3 units wide (pixels on Excel for Windows, points on Excel for Mac),
and a third that fits a line of its own but none with the second (rows 4 to 9). The words of the
last two are asked again with a space after them and nothing else (rows 10 and 11). Two column
widths, one made for each platform, in five alignments (:data:`VARIANTS`), a column each. Both
platforms read them all. ``read`` writes ``tests/captures/line_spaces.tsv``: ``text_style``'s
``lines``, ``line_tops`` and ink box of each cell.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font

from capture import cli, text_style, wrap_spaces
from capture.text_style import Case

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "line_spaces"
OUTPUT = ROOT / "tests" / "captures" / "line_spaces.tsv"
GROUP = "line_spaces"
MARKERS = ("B2", "J20")
VARIANTS = ("wrap", "shrink", "indent", "justify", "distributed")
SIZES = tuple(c for c in wrap_spaces.COLUMN_LIST if c.key in ("w091", "m090"))
LESS = (8, 7, 6, 5, 4, 3)
ENDING = (4, 3)
"""How much narrower than the column the first two words are; and those with a space after them."""
LETTERS = "CDEFGHIKLM"
HEIGHT = 62.0


def fill(ws: Any) -> list[Case]:
    """Lay the texts out on a worksheet; its cases."""
    found = []
    for row in range(4, 4 + len(LESS) + len(ENDING)):
        ws.row_dimensions[row].height = HEIGHT
    columns = [(size, variant) for size in SIZES for variant in VARIANTS]
    for letter, (size, variant) in zip(LETTERS, columns, strict=True):
        ws.column_dimensions[letter].width = size.size / (7 if size.platform == "windows" else 6)
        room = wrap_spaces.room(size, variant)
        asked = [(less, "") for less in LESS] + [(less, " ") for less in ENDING]
        for row, (less, ending) in enumerate(asked, 4):
            text = wrap_spaces.Case(size, variant, room - less).text
            cell = ws[f"{letter}{row}"]
            cell.value = " ".join(text.split(" ")[:2]) + ending if ending else text
            cell.font = Font(name=size.cell[0], sz=size.cell[1], family=2)
            cell.alignment = Alignment(**wrap_spaces.VARIANTS[variant][0])
            name = f"{size.key} {variant} less {less}{' and a space' if ending else ''}"
            found.append(Case(GROUP, name, cell.coordinate, ("lines", "ink")))
    return found


def cases() -> list[Case]:
    """Every case, in order."""
    return fill(openpyxl.Workbook().active)


def records(cap: Any) -> list[dict[str, str]]:
    """Every case measured in one capture of the window, in ``text_style.COLUMNS``' keys."""
    out = []
    for case in cases():
        found = text_style.measure(cap, case)
        if found is None:
            continue
        reads = {k: cap.value(case.cell, read) or "" for k, read in text_style.READS.items()}
        named = {"group": case.group, "name": case.name, "zoom": str(cap.zoom), "cell": case.cell}
        out.append({**named, **reads, **found})
    return out


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(fill, cells=text_style._cells(cases()), out=BUILD_DIR, markers=MARKERS, name=GROUP)
    write()


def write() -> None:
    """Measure the saved capture again (no Excel) and write ``line_spaces.tsv``."""
    from capture.screen.run import header, load

    (cap,) = load(BUILD_DIR)
    found = records(cap)
    with OUTPUT.open("w", encoding="utf-8", newline="\n") as out:
        for key, value in header(BUILD_DIR).items():
            if key not in ("markers", "suite", "workbooks_open_after", "zooms"):
                out.write(f"# {key}: {value}\n")
        out.write(f"# suite: {GROUP}\n" + "\t".join(text_style.COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record.get(c, "") for c in text_style.COLUMNS) + "\n")
    print(f"{len(found)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        args.folder.mkdir(parents=True, exist_ok=True)
        wb = openpyxl.Workbook()
        print(f"{len(fill(wb.active))} cases in {args.folder / 'line_spaces.xlsx'}")
        wb.save(args.folder / "line_spaces.xlsx")
    elif args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
