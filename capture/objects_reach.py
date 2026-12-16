"""Capture where Excel draws objects on a sheet of no value and past a sheet's values (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run objects_reach
    uv run --group capture python -m capture.screen read objects_reach  # the saved captures again
    uv run --group capture python -m capture.objects_reach build PATH   # the workbooks only

ARCHITECTURE.md §4.22. Two workbooks (the windows), each one sheet whose columns and rows past
its values have sizes of their own:

- ``only``: no value; column D 20 characters wide, row 5 30 points high; a picture from C3 to
  E7, a rectangle from F9 to H11 and an absolutely placed rectangle under them.
- ``past``: values in A1:A3; column E 25 characters wide, row 8 35 points high, column G
  hidden; a picture from D6 to F10, a one-cell rectangle at H12 and a rectangle from F13 to I15,
  across the hidden column.

Each object is one solid color (``ROLES``). Measured per window, in the region ``REGION``: for
each role, the bounding box of the pixels that blend the paper with its color at least a third
of the way, in points from A1's top-left corner, and their count in square points (the suite
``shape_core``'s measure). ``read`` writes ``tests/captures/objects_reach.tsv``.
"""

from __future__ import annotations

import sys
from collections.abc import Callable
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import EMU, Pic, Shape, add_pictures, png
from capture.picture_place import at

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "objects_reach"
OUTPUT = ROOT / "tests" / "captures" / "objects_reach.tsv"
ZOOMS = (100,)
MARKERS = ("A1", "M24")
REGION = ("B2", "L22")
ROLES = {"picture": "1F77B4", "shape": "D62728", "other": "2CA02C"}
COLUMNS = ("window", "region", *(f"{r}_{w}" for r in ROLES for w in ("box", "area")))


def _rgb(role: str) -> tuple[int, int, int]:
    color = ROLES[role]
    return int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)


def _objects(window: str) -> list[Any]:
    if window == "only":
        return [
            Pic("twoCell", at("C3"), at("E7"), image=png(4, 4, (_rgb("picture"),)),
                name="picture"),
            Shape("twoCell", at("F9"), at("H11"), fill=ROLES["shape"], name="shape"),
            Shape("absolute", pos=(60 * EMU, 230 * EMU), ext=(50 * EMU, 20 * EMU),
                  fill=ROLES["other"], name="other"),
        ]  # fmt: skip
    return [
        Pic("twoCell", at("D6"), at("F10"), image=png(4, 4, (_rgb("picture"),)), name="picture"),
        Shape("oneCell", at("H12"), ext=(60 * EMU, 25 * EMU), fill=ROLES["shape"], name="shape"),
        Shape("twoCell", at("F13"), at("I15"), fill=ROLES["other"], name="other"),
    ]


WINDOWS = ("only", "past")


def fill(window: str) -> Callable[[Any], list[str]]:
    def write(ws: Any) -> list[str]:
        if window == "only":
            ws.column_dimensions["D"].width = 20
            ws.row_dimensions[5].height = 30
        else:
            for row in ws["A1:A3"]:  # outside the region: text's colored fringes are no role
                for cell in row:
                    cell.value = cell.row * 10 + cell.column
            ws.column_dimensions["E"].width = 25
            ws.row_dimensions[8].height = 35
            ws.column_dimensions["G"].hidden = True
        return list(REGION)

    return write


def postprocess(window: str) -> Callable[[Path], None]:
    def edit(path: Path) -> None:
        add_pictures(path, _objects(window))

    return edit


def build(folder: Path) -> list[Path]:
    """The workbooks ``objects_reach_<window>.xlsx`` in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"objects_reach_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """The window's record: each role's box and area in the region."""
    from capture.picture_place import _gridline
    from capture.sparklines import roles

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    rgb = {role: _rgb(role) for role in ROLES}
    role_of = roles(rgb)
    first, last = REGION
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
    record = {"window": window, "region": f"{first}:{last}"}
    for role, pixels in found.items():
        if pixels:
            xs, ys = [p[0] for p in pixels], [p[1] for p in pixels]
            record[f"{role}_box"] = ",".join(
                f"{round(base + (px - edge) / scale, 3):g}"
                for px, edge, base in ((min(xs), left, x0), (min(ys), top, y0),
                                       (max(xs) + 1, left, x0), (max(ys) + 1, top, y0))
            )  # fmt: skip
            record[f"{role}_area"] = f"{round(len(pixels) / scale**2, 2):g}"
    return [record]


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=["A1", *REGION], out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"objects_reach_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``objects_reach.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [
        r for window in WINDOWS for cap in load(BUILD_DIR / window) for r in measure(cap, window)
    ]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: objects_reach\n" + "\t".join(COLUMNS) + "\n")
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
