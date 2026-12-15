"""Capture where Excel draws a picture for each anchor, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run picture_place
    uv run --group capture python -m capture.screen read picture_place  # the saved captures again
    uv run --group capture python -m capture.picture_place build PATH   # the workbook only

ARCHITECTURE.md §4.22. One sheet at zoom 100, default column widths and row heights but for three
fractional-width columns (M, N, O) and the hidden row 21, row 29 and column AD. Each case is one
picture of a solid color of its own (:data:`CASES`), written into the drawing after the save
(``postprocess``, ``capture/drawing.py``). Groups:

- ``anchors``: a two-cell anchor on cell corners and with offsets; a one-cell anchor; an absolute
  anchor; an offset past its cell; offsets of 0.25 to 1 pt; a two-cell anchor across
  fractional-width columns; one whose ``from`` and ``to`` are the same corner; ``editAs`` values.
- ``hidden_rows``: two-cell anchors spanning, starting in, ending in and wholly in hidden row 21;
  one-cell anchors spanning and starting in hidden row 29, and one wholly in it; an absolute
  anchor over it.
- ``hidden_columns``: two-cell anchors spanning, starting in, ending in and wholly in hidden column
  AD; a one-cell anchor starting in it.

Measured per case: the bounding box of the pixels within 40 of its color inside its scan region
(``region``), in points from A1's top-left corner (``left``, ``top``, ``right``, ``bottom``):
from the region's first cell's gridlines on screen, plus that cell's place in Excel's geometry;
empty where nothing of its color is drawn. ``read`` writes ``tests/captures/picture_place.tsv``.
The Windows job group ``picture_place`` captures the same window.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string

from capture import cli
from capture.drawing import EMU, Pic, add_pictures, png

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "picture_place"
OUTPUT = ROOT / "tests" / "captures" / "picture_place.tsv"
ZOOMS = (100,)
HIDDEN_ROWS = (21, 29)
HIDDEN_COLUMN = "AD"
FRACTIONAL = {"M": 9.71, "N": 13.29, "O": 7.14}
COLUMNS = ("group", "case", "region", "color", "left", "top", "right", "bottom")


def at(cell: str, dx: float = 0, dy: float = 0) -> tuple[int, int, int, int]:
    """A marker: ``cell`` (``"C3"``) and offsets in points, as 0-based EMU."""
    letters = cell.rstrip("0123456789")
    return (
        column_index_from_string(letters) - 1,
        round(dx * EMU),
        int(cell[len(letters) :]) - 1,
        round(dy * EMU),
    )


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    region: tuple[str, str]
    """The scan region's top-left and bottom-right cells (none hidden)."""
    pic: Pic


def _two(
    start: str,
    end: str,
    dx0: float = 0.0,
    dy0: float = 0.0,
    dx1: float = 0.0,
    dy1: float = 0.0,
    edit_as: str | None = None,
) -> Pic:
    return Pic("twoCell", at(start, dx0, dy0), at(end, dx1, dy1), edit_as=edit_as)


def _one(start: str, w: float, h: float, dx: float = 0.0, dy: float = 0.0) -> Pic:
    return Pic("oneCell", at(start, dx, dy), ext=(round(w * EMU), round(h * EMU)))


def _abs(x: float, y: float, w: float, h: float) -> Pic:
    size = (round(w * EMU), round(h * EMU))
    return Pic("absolute", pos=(round(x * EMU), round(y * EMU)), ext=size)


CASES: tuple[Case, ...] = (
    Case("anchors", "two-cell on corners", ("B2", "G8"), _two("C3", "E6")),
    Case("anchors", "two-cell with offsets", ("G2", "L8"), _two("H3", "J6", 10, 4, 20, 6)),
    Case("anchors", "one-cell", ("L2", "Q8"), _one("M3", 90, 40, 5, 3)),
    Case("anchors", "absolute", ("Q2", "W9"), _abs(950, 50, 60, 30)),
    Case("anchors", "offset past its cell", ("B10", "H17"), _two("C11", "F16", 100, 40)),
    *(
        Case("anchors", f"offset {q:g} pt", (f"{c}10", f"{c}12"), _one(f"{c}11", 10, 10, q, q))
        for c, q in zip(("H", "I", "J", "K"), (0.25, 0.5, 0.75, 1.0), strict=True)
    ),
    Case("anchors", "fractional-width columns", ("L10", "P16"), _two("M11", "O14")),
    Case("anchors", "from equal to to", ("Q10", "S14"), _two("R12", "R12")),
    Case("anchors", "editAs absolute", ("T10", "X16"), _two("U11", "W14", edit_as="absolute")),
    Case("hidden_rows", "two-cell spanning", ("B18", "G25"), _two("C20", "E23")),
    Case("hidden_rows", "two-cell starting in", ("G18", "L25"), _two("H21", "J24", 0, 5)),
    Case("hidden_rows", "two-cell ending in", ("L18", "Q25"), _two("M20", "O21", 0, 0, 0, 10)),
    Case("hidden_rows", "two-cell wholly in", ("Q18", "V25"), _two("R21", "T21", 0, 2, 0, 10)),
    Case("hidden_rows", "one-cell spanning", ("B26", "G33"), _one("C28", 60, 45)),
    Case("hidden_rows", "one-cell starting in", ("G26", "L33"), _one("H29", 60, 35, 0, 5)),
    Case("hidden_rows", "one-cell wholly in", ("L26", "Q33"), _one("M29", 60, 5, 0, 2)),
    Case("hidden_rows", "absolute over it", ("Q26", "W34"), _abs(1000, 410, 60, 45)),
    Case("hidden_columns", "two-cell spanning", ("AA2", "AG8"), _two("AC3", "AE6")),
    Case("hidden_columns", "two-cell starting in", ("AA9", "AG14"), _two("AD10", "AF13", 5)),
    Case("hidden_columns", "two-cell ending in", ("AA15", "AG20"), _two("AB16", "AD19", 0, 0, 10)),
    Case("hidden_columns", "two-cell wholly in", ("AA22", "AG26"), _two("AD23", "AD25", 2, 0, 10)),
    Case("hidden_columns", "one-cell starting in", ("AA27", "AG33"), _one("AD28", 60, 35, 5)),
)
PALETTE = (
    (230, 25, 75), (60, 180, 75), (0, 130, 200), (245, 130, 48), (145, 30, 180), (70, 200, 200),
    (210, 180, 0), (0, 128, 128), (170, 110, 40), (128, 0, 0), (0, 0, 128), (128, 128, 0),
    (255, 90, 0), (0, 90, 255), (100, 160, 0), (200, 0, 100), (0, 170, 110), (120, 60, 200),
    (220, 60, 0), (0, 100, 60), (90, 0, 160), (180, 120, 0), (0, 60, 140), (160, 0, 40),
    (40, 140, 220), (110, 80, 0),
)  # fmt: skip
"""One color a case: saturated, none near white, the gridline gray or the markers' magenta."""
MARKERS = ("B1", "AH36")


def colors() -> dict[str, tuple[int, int, int]]:
    return {case.name: PALETTE[k] for k, case in enumerate(CASES)}


def measured() -> list[str]:
    """Every cell whose geometry the measuring reads: A1 and each region's corners."""
    return ["A1", *dict.fromkeys(cell for case in CASES for cell in case.region)]


def pictures() -> list[Pic]:
    """Each case's picture, in z-order, in its color."""
    shade = colors()
    return [
        Pic(**{**case.pic.__dict__, "image": png(4, 4, (shade[case.name],)), "name": case.name})
        for case in CASES
    ]


def fill(ws: Any) -> list[str]:
    """Hide rows 21 and 29 and column AD; set M, N and O's widths; the regions' corners."""
    for row in HIDDEN_ROWS:
        ws.row_dimensions[row].hidden = True
    ws.column_dimensions[HIDDEN_COLUMN].hidden = True
    for letter, width in FRACTIONAL.items():
        ws.column_dimensions[letter].width = width
    return measured()


def postprocess(path: Path) -> None:
    add_pictures(path, pictures())


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Pictures"
    placed = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return placed


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=measured(),
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="picture_place",
        postprocess=postprocess,
    )
    write()


def _gridline(cap: Any, cell: str) -> tuple[int, int]:
    """The pixel column and row of ``cell``'s left and top gridlines on screen: the gridline
    pixel nearest the located grid's estimate (which can be a unit off down the sheet) across,
    and the first pixel row of the gridline down.

    A row's top on the sheet is the first pixel row of the gridline above it: a filled rectangle
    anchored there starts on that row, as the row's fill does, on both platforms (the Mac's
    gridline is two device pixels, Windows' one; xlformat's CAPTURING item 159). Across, the
    column the estimate is nearest is kept, the second of the Mac's two (no capture in this
    repository places a column's left edge on either).
    """
    from capture.screen.ink import nearest

    gray = {"grid": cap.gridline}
    x, y = round(cap.edge(cell, "left")), round(cap.edge(cell, "top"))
    across = round(cap.edge(cell, "cx"))  # a row of pixels inside the cell, for the column
    down = round(cap.edge(cell, "cy"))
    xs = [i for i in range(x - 4, x + 5) if nearest(cap.image.pixel(i, down), gray, 20) == "grid"]
    ys = [j for j in range(y - 4, y + 5) if nearest(cap.image.pixel(across, j), gray, 20) == "grid"]
    row = min(ys, key=lambda j: abs(j - y)) if ys else y
    while ys and row - 1 in ys:  # up to the gridline's first pixel row
        row -= 1
    return (min(xs, key=lambda i: abs(i - x)) if xs else x), row


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's record."""
    return measure_cases(cap, CASES, colors())


def measure_cases(
    cap: Any, cases: tuple[Case, ...], shade: dict[str, tuple[int, int, int]]
) -> list[dict[str, str]]:
    """Each case's record: the bounding box of its color in its region (``measure``)."""
    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale  # the display's own: 2 on the Mac's 2x screen
    records = []
    for case in cases:
        first, last = case.region
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        want = shade[case.name]
        xs, ys = [], []
        for y in range(top, bottom):
            for x in range(left, right):
                rgb = cap.image.pixel(x, y)
                if sum((a - b) ** 2 for a, b in zip(rgb, want, strict=True)) <= 40**2:
                    xs.append(x)
                    ys.append(y)
        record = {
            "group": case.group,
            "case": case.name,
            "region": f"{first}:{last}",
            "color": "".join(f"{c:02X}" for c in want),
        }
        if xs:
            # From the region's first cell's gridlines on screen, plus that cell's place in
            # Excel's geometry: a long distance in pixels would carry the located grid's error.
            cell = cap.geometry[first]
            x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]

            def points(px: int, edge: int, base: float) -> str:
                return f"{round(base + (px - edge) / scale, 3):g}"

            record.update(
                left=points(min(xs), left, x0),
                top=points(min(ys), top, y0),
                right=points(max(xs) + 1, left, x0),
                bottom=points(max(ys) + 1, top, y0),
            )
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``picture_place.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: picture_place\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        placed = build(args.folder)
        print(f"{len(placed)} cells in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
