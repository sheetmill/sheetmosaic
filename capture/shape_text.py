"""Capture how Excel lays out text in shapes and text boxes, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run shape_text
    uv run --group capture python -m capture.screen read shape_text  # the saved captures again
    uv run --group capture python -m capture.shape_text build PATH   # the workbooks only

ARCHITECTURE.md §4.22. Two workbooks (the windows), one rectangle of no fill and no outline a
case, its text black capitals (no descenders: a line's ink ends on its baseline), written into
the drawing after the save (``capture/drawing.py``), each in a scan region of 6 columns by 10
rows, the shape 4 columns by 6 rows from the region's second column and row:

- ``place``: one line in each anchor (top, middle, bottom) and alignment (left, center,
  right); insets of 0 and the default; long text wrapped, not wrapped, clipped and spilling
  out; two paragraphs with space before; vertical text turned each way; text that fits its
  shape (``spAutoFit``) and text shrunk (``normAutofit`` with a font scale).
- ``fonts``: a wrapped paragraph in Calibri, Arial, Times New Roman, Arial Narrow and Courier
  New, at 9 and 14 points.

Measured per case, in its region: each line of ink (rows of dark pixels, or columns for
vertical text) as its top, bottom, left and right in points from the region's top-left
gridline on screen. ``read`` writes ``tests/captures/shape_text.tsv``.
"""

from __future__ import annotations

import sys
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import Shape, add_pictures
from capture.picture_place import at

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "shape_text"
OUTPUT = ROOT / "tests" / "captures" / "shape_text.tsv"
ZOOMS = (100,)
MARKERS = ("A1", "AJ48")
COLUMNS = ("window", "case", "region", "axis", "lines")
STARTS = ("B", "I", "P", "W", "AD")
"""Each band's regions start in these columns, 6 columns wide with a spacer between."""
NONE = "<a:noFill/><a:ln><a:noFill/></a:ln>"
SHORT = "HELLO WORLD"
LONG = "THE LAZY BROWN FOX HIDES UNDER THE WIDE OAK TREE BY THE RIVER"
WIDE = "THE LAZY BROWN FOX HIDES UNDER THE"
"""Wider than a shape's text room, narrower than the region past the shape's left edge."""
SHRUNK = '<a:normAutofit fontScale="62500" lnSpcReduction="20000"/>'


@dataclass(frozen=True)
class Case:
    window: str
    name: str
    body: str
    axis: str = "y"


def _run(text: str, font: str = "Calibri", size: float = 11) -> str:
    return (f'<a:r><a:rPr lang="en-US" sz="{round(size * 100)}"><a:solidFill><a:srgbClr '
            f'val="000000"/></a:solidFill><a:latin typeface="{font}"/></a:rPr>'
            f"<a:t>{text}</a:t></a:r>")  # fmt: skip


def _body(
    paragraphs: str,
    anchor: str = "t",
    wrap: str = "square",
    insets: str = "",
    overflow: str = "overflow",
    vert: str = "",
    fit: str = "",
) -> str:
    vertical = f' vert="{vert}"' if vert else ""
    return (f'<xdr:txBody><a:bodyPr vertOverflow="{overflow}" horzOverflow="{overflow}" '
            f'wrap="{wrap}" anchor="{anchor}"{insets}{vertical} rtlCol="0">{fit}</a:bodyPr>'
            f"<a:lstStyle/>{paragraphs}</xdr:txBody>")  # fmt: skip


def _p(
    text: str, align: str = "l", font: str = "Calibri", size: float = 11, before: str = ""
) -> str:
    return f'<a:p><a:pPr algn="{align}">{before}</a:pPr>{_run(text, font, size)}</a:p>'


def _cases() -> list[Case]:
    found = [
        Case("place", f"{anchor} {align}", _body(_p(SHORT, align), anchor))
        for anchor in ("t", "ctr", "b")
        for align in ("l", "ctr", "r")
    ]
    zero = ' lIns="0" tIns="0" rIns="0" bIns="0"'
    found += [
        Case("place", "insets 0", _body(_p(SHORT), insets=zero)),
        Case("place", "insets default", _body(_p(SHORT))),
        Case("place", "wrapped", _body(_p(LONG))),
        Case("place", "not wrapped", _body(_p(WIDE), wrap="none")),
        Case("place", "clipped", _body(_p(" ".join([LONG] * 5)), overflow="clip")),
        Case("place", "spilling", _body(_p(" ".join([LONG] * 5)))),
        Case("place", "paragraphs",
             _body(_p(SHORT) + _p(SHORT, before='<a:spcBef><a:spcPts val="600"/></a:spcBef>'))),
        Case("place", "vertical", _body(_p(SHORT), vert="vert"), "x"),
        Case("place", "vertical 270", _body(_p(SHORT), vert="vert270"), "x"),
        Case("place", "fit to text", _body(_p(SHORT), fit="<a:spAutoFit/>")),
        Case("place", "shrunk", _body(_p(f"{LONG} {LONG}", size=14), fit=SHRUNK)),
    ]  # fmt: skip
    found += [
        Case("fonts", f"{font} {size}", _body(_p(LONG, font=font, size=size)))
        for font in ("Calibri", "Arial", "Times New Roman", "Arial Narrow", "Courier New")
        for size in (9, 14)
    ]
    return found


CASES = tuple(_cases())
WINDOWS = ("place", "fonts")


def _letter(column: str, step: int) -> str:
    index = 0
    for ch in column:
        index = index * 26 + ord(ch) - 64
    index += step
    out = ""
    while index:
        index, rest = divmod(index - 1, 26)
        out = chr(65 + rest) + out
    return out


def _of(window: str) -> list[Case]:
    return [c for c in CASES if c.window == window]


def region(k: int) -> tuple[str, str]:
    """A window's ``k``-th scan region: five a band of 10 rows, bands 11 rows apart from row 2."""
    column, row = STARTS[k % 5], 2 + 11 * (k // 5)
    return f"{column}{row}", f"{_letter(column, 5)}{row + 9}"


def shapes(window: str) -> list[Shape]:
    placed = []
    for k, case in enumerate(_of(window)):
        first, _ = region(k)
        column, row = first.rstrip("0123456789"), int(first.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
        start, end = at(f"{_letter(column, 1)}{row + 1}"), at(f"{_letter(column, 5)}{row + 7}")
        placed.append(Shape("twoCell", start, end, paint=NONE, body=case.body, name=case.name))
    return placed


def measured(window: str) -> list[str]:
    return ["A1", *dict.fromkeys(c for k in range(len(_of(window))) for c in region(k))]


def fill(window: str) -> Callable[[Any], list[str]]:
    def write(ws: Any) -> list[str]:
        return measured(window)

    return write


def postprocess(window: str) -> Callable[[Path], None]:
    def edit(path: Path) -> None:
        add_pictures(path, shapes(window))

    return edit


def build(folder: Path) -> list[Path]:
    """The workbooks ``shape_text_<window>.xlsx`` in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"shape_text_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Every case's lines of ink: top, bottom, left and right in points from its region."""
    from capture.picture_place import _gridline
    from capture.screen.ink import bands, is_dark

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    records = []
    for k, case in enumerate(_of(window)):
        first, last = region(k)
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]
        box = (left + 2, top + 2, right, bottom)  # past the region's own gridlines
        lines = []
        for start, length in bands(cap, box, is_dark, case.axis):
            if case.axis == "y":
                found = [x for y in range(start, start + length) for x in range(box[0], box[2])
                         if is_dark(cap.image.pixel(x, y))]  # fmt: skip
                edges = (min(found), start, max(found) + 1, start + length)
            else:
                found = [y for x in range(start, start + length) for y in range(box[1], box[3])
                         if is_dark(cap.image.pixel(x, y))]  # fmt: skip
                edges = (start, min(found), start + length, max(found) + 1)
            lines.append(",".join(
                f"{round(base + (px - edge) / scale, 3):g}"
                for px, edge, base in ((edges[0], left, x0), (edges[1], top, y0),
                                       (edges[2], left, x0), (edges[3], top, y0))
            ))  # fmt: skip
        records.append({"window": window, "case": case.name, "region": f"{first}:{last}",
                        "axis": case.axis, "lines": ";".join(lines)})  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=measured(window), out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"shape_text_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``shape_text.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: shape_text\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        paths = build(args.folder)
        print(f"{len(paths)} workbooks in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
