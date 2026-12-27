"""Capture whether the space at a line's break counts in the lines Excel draws (§4.7).

    uv run --group capture python -m capture.line_spaces build FOLDER  # the workbooks, no Excel
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.line_spaces run [SESSION]
    uv run --group capture python -m capture.line_spaces read [SESSION ...]  # saved captures again

``wrap_spaces`` asks it of the rows Excel fits; here the rows are 62 points high, whatever their
text, and the lines are counted in the window at zoom 100. The texts are that suite's: two words
together the column less 8 to 3 units wide (pixels on Excel for Windows, points on Excel for Mac),
and a third that fits a line of its own but none with the second (rows 4 to 9). The words of the
last two are asked again with a space after them and nothing else (rows 10 and 11). Two column
widths, one made for each platform, in five alignments (:data:`VARIANTS`), a column each. Both
platforms read them all. ``read`` writes ``tests/captures/line_spaces.tsv``: ``text_style``'s
``lines``, ``line_tops`` and ink box of each cell.

``SESSIONS`` ask the same texts again, each in an Excel started for it alone, for whether
right-to-left text changes the lines: after another workbook (``after_*``), which holds a plain
word, a Hebrew one or a plain one read right to left, opened, drawn and closed first; and in a
workbook that holds such a word itself (``holds_*``), in a cell below the texts or on a second
sheet that is never shown. ``run SESSION`` takes one, since Excel must be started anew for each,
and writes ``tests/captures/line_spaces_<session>.tsv``.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font

from capture import cli, text_style, wrap_spaces
from capture.text_style import HEBREW, Case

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
WORDS = {"plain": ("abc!", 0), "hebrew": (HEBREW, 0), "order": ("abc!", 2)}
"""The word a session's other workbook or cell holds, and its reading order (2: right to left)."""
SESSIONS = (
    "after_plain",
    "after_hebrew",
    "after_order",
    "holds_hebrew",
    "holds_order",
    "holds_hebrew_elsewhere",
)
WORD_CELL = "C14"
"""The word's cell, below the texts."""


def put_word(ws: Any, word: str) -> None:
    """Write one of :data:`WORDS` in a cell that wraps nothing."""
    text, order = WORDS[word]
    ws[WORD_CELL] = text
    ws[WORD_CELL].alignment = Alignment(readingOrder=order)


def first_word(session: str) -> str | None:
    """The word of the workbook a session opens first, or ``None`` where it opens none."""
    return session.removeprefix("after_") if session.startswith("after_") else None


def fill_session(ws: Any, session: str) -> list[Case]:
    """The texts' worksheet as a session opens it; its cases."""
    if session == "holds_hebrew_elsewhere":
        put_word(ws.parent.create_sheet("Other"), "hebrew")
    elif session.startswith("holds_"):
        put_word(ws, session.removeprefix("holds_"))
    return fill(ws)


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


def suite_name(session: str | None) -> str:
    """The suite's name in one session: its file's, its workbook's and its folder's."""
    return f"{GROUP}_{session}" if session else GROUP


def run(session: str | None = None) -> None:
    """Capture the window, then write the TSV (needs Excel, started for this session alone)."""
    from capture.screen.run import capture

    name = suite_name(session)
    word = first_word(session) if session else None
    if word:
        folder = BUILD_DIR.with_name(f"{name}_first")
        capture(lambda ws: put_word(ws, word), [WORD_CELL], folder, markers=MARKERS, name="first")
    capture(
        (lambda ws: fill_session(ws, session)) if session else fill,
        cells=text_style._cells(cases()),
        out=BUILD_DIR.with_name(name),
        markers=MARKERS,
        name=name,
    )
    write(session)


def write(session: str | None = None) -> None:
    """Measure a saved capture again (no Excel) and write its TSV."""
    from capture.screen.run import header, load

    name = suite_name(session)
    build, output = BUILD_DIR.with_name(name), OUTPUT.with_name(f"{name}.tsv")
    (cap,) = load(build)
    found = records(cap)
    with output.open("w", encoding="utf-8", newline="\n") as out:
        for key, value in header(build).items():
            if key not in ("markers", "suite", "workbooks_open_after", "zooms"):
                out.write(f"# {key}: {value}\n")
        out.write(f"# suite: {name}\n" + "\t".join(text_style.COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record.get(c, "") for c in text_style.COLUMNS) + "\n")
    print(f"{len(found)} rows written to {output}")


def main(argv: list[str]) -> int:
    sessions = cli.groups(SESSIONS, metavar="SESSION")
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": sessions, "read": sessions})
    if args.action == "build":
        args.folder.mkdir(parents=True, exist_ok=True)
        for session in (None, *SESSIONS):
            wb = openpyxl.Workbook()
            found = fill_session(wb.active, session) if session else fill(wb.active)
            path = args.folder / f"{suite_name(session)}.xlsx"
            wb.save(path)
            print(f"{len(found)} cases in {path}")
    elif args.action == "run":
        if len(args.groups) > 1:
            raise SystemExit("one session a run: Excel is started anew for each")
        run(*args.groups)
    else:
        for session in args.groups or [None]:
            write(session)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
