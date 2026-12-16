"""Capture how Excel draws a shape's geometry, fill, outline, arrowheads and shadow (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run shape_core
    uv run --group capture python -m capture.screen read shape_core  # the saved captures again
    uv run --group capture python -m capture.shape_core build PATH   # the workbook only

ARCHITECTURE.md §4.22. One shape a case, written into the drawing after the save
(``capture/drawing.py``), in a scan region of its own; its fill, outline and shadow each in a role
color (``ROLES``). Groups of cases:

- ``geometry``: a rectangle, rounded rectangles at the default and another adjust value, an
  ellipse, a line and a straight connector.
- ``widths``: an unfilled rectangle's outline at 0.25 to 6 points: where the line falls.
- ``dashes``: preset dashes on an unfilled rectangle.
- ``ends``: arrowheads of each kind and size on a line.
- ``shadows``: outer shadows in four directions and at three blurs.
- ``more``: a half-opaque fill; a rectangle and a line turned.

Measured per case, in its region: for each role, the bounding box of the pixels that blend the
paper with its color at least a third of the way, in points from A1's top-left corner, and their
count in square points (``<role>_box``, ``<role>_area``). ``read`` writes
``tests/captures/shape_core.tsv``. The Windows job group ``shape_core`` captures the same window.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import EMU, Shape, add_pictures
from capture.picture_place import at

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "shape_core"
OUTPUT = ROOT / "tests" / "captures" / "shape_core.tsv"
ZOOMS = (100,)
MARKERS = ("A1", "AK50")
ROLES = {"fill": "1F77B4", "line": "D62728", "shadow": "2CA02C"}
COLUMNS = ("group", "case", "region", *(f"{r}_{w}" for r in ROLES for w in ("box", "area")))
PT = EMU


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    shape: Shape


def _cases() -> list[Case]:
    f, ln, sh = ROLES["fill"], ROLES["line"], ROLES["shadow"]
    found = [
        Case("geometry", "rect", Shape(geometry="rect", fill=f, line=(PT, ln))),
        Case("geometry", "roundRect", Shape(geometry="roundRect", fill=f, line=(PT, ln))),
        Case("geometry", "roundRect adj 30000",
             Shape(geometry="roundRect", fill=f, line=(PT, ln), adjust=(("adj", 30000),))),
        Case("geometry", "ellipse", Shape(geometry="ellipse", fill=f, line=(PT, ln))),
        Case("geometry", "line", Shape(geometry="line", fill=None, line=(2 * PT, ln))),
        Case("geometry", "straightConnector1",
             Shape(geometry="straightConnector1", fill=None, line=(2 * PT, ln))),
    ]  # fmt: skip
    found += [
        Case("widths", f"outline {width:g} pt", Shape(fill=None, line=(round(width * PT), ln)))
        for width in (0.25, 0.75, 1.5, 3, 6)
    ]
    found += [
        Case("dashes", dash, Shape(fill=None, line=(round(1.5 * PT), ln), dash=dash))
        for dash in ("dash", "sysDot", "lgDashDot")
    ]
    found += [
        Case("ends", f"{kind} {size}",
             Shape(geometry="line", fill=None, line=(2 * PT, ln), tail=(kind, size, size)))
        for kind, size in (("triangle", "med"), ("stealth", "lg"), ("diamond", "sm"),
                           ("oval", "med"), ("arrow", "med"))
    ]  # fmt: skip
    found += [
        Case("shadows", f"shadow {name}",
             Shape(fill=f, line=None, shadow=(blur * PT, 4 * PT, direction, sh, 100000)))
        for name, blur, direction in (("right down", 0, 45), ("left down", 0, 135),
                                      ("right up", 0, 315), ("blur 4", 4, 45), ("blur 10", 10, 45))
    ]  # fmt: skip
    found += [
        Case("more", "fill half opaque", Shape(fill=f, alpha=50000)),
        Case("more", "rect turned 30", Shape(fill=f, line=(PT, ln), rotation=30)),
        Case("more", "line turned 45", Shape(geometry="line", fill=None, line=(2 * PT, ln),
                                             rotation=45)),
    ]  # fmt: skip
    return found


CASES = tuple(_cases())
STARTS = ("B", "I", "P", "W", "AD")
"""Each band's regions start in these columns, 6 columns wide with a spacer between."""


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


def region(k: int) -> tuple[str, str]:
    """Case ``k``'s scan region: five a band of 7 rows, bands 8 rows apart from row 2."""
    column, row = STARTS[k % 5], 2 + 8 * (k // 5)
    return f"{column}{row}", f"{_letter(column, 5)}{row + 6}"


def shapes() -> list[Shape]:
    """Each case's shape, anchored in its region: 3 columns by 3 rows, a cell in from its corner."""
    placed = []
    for k, case in enumerate(CASES):
        first, _ = region(k)
        column, row = first.rstrip("0123456789"), int(first.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
        start = at(f"{_letter(column, 1)}{row + 2}")
        end = at(f"{_letter(column, 4)}{row + 5}")
        placed.append(replace(case.shape, anchor="twoCell", start=start, end=end, name=case.name))
    return placed


def measured() -> list[str]:
    return ["A1", *dict.fromkeys(cell for k in range(len(CASES)) for cell in region(k))]


def fill(ws: Any) -> list[str]:
    return measured()


def postprocess(path: Path) -> None:
    add_pictures(path, shapes())


def build(folder: Path) -> list[str]:
    """The workbook ``shape_core.xlsx`` in ``folder``; the cells measured."""
    path = folder / "shape_core.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Shapes"
    placed = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return placed


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(fill, cells=measured(), out=BUILD_DIR, markers=MARKERS, zooms=ZOOMS,
            name="shape_core", postprocess=postprocess)  # fmt: skip
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's record: each role's box and area in its region."""
    from capture.picture_place import _gridline
    from capture.sparklines import roles

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    rgb = {role: tuple(int(c[k : k + 2], 16) for k in (0, 2, 4)) for role, c in ROLES.items()}
    role_of = roles(rgb)
    records = []
    for k, case in enumerate(CASES):
        first, last = region(k)
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]
        found: dict[str, list[tuple[int, int]]] = {role: [] for role in ROLES}
        for y in range(top, bottom):
            for x in range(left, right):
                role = role_of(cap.image.pixel(x, y))
                if role is not None:
                    found[role].append((x, y))
        record = {"group": case.group, "case": case.name, "region": f"{first}:{last}"}
        for role, pixels in found.items():
            if pixels:
                xs, ys = [p[0] for p in pixels], [p[1] for p in pixels]
                record[f"{role}_box"] = ",".join(
                    f"{round(base + (px - edge) / scale, 3):g}"
                    for px, edge, base in ((min(xs), left, x0), (min(ys), top, y0),
                                           (max(xs) + 1, left, x0), (max(ys) + 1, top, y0))
                )  # fmt: skip
                record[f"{role}_area"] = f"{round(len(pixels) / scale**2, 2):g}"
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``shape_core.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: shape_core\n" + "\t".join(COLUMNS) + "\n")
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
