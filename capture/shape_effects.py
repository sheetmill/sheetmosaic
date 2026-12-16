"""Capture how Excel draws gradient fills and a shape's effects, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run shape_effects
    uv run --group capture python -m capture.screen read shape_effects  # the saved captures again
    uv run --group capture python -m capture.shape_effects build PATH   # the workbooks only

ARCHITECTURE.md §4.22. Three workbooks (the windows), one rectangle (or another preset) a case,
written into the drawing after the save (``capture/drawing.py``), each in a scan region of its
own, 8 columns by 15 rows, the shape 4 columns by 4 rows from the region's fourth row and third
column:

- ``gradients``: two-color linear gradients at 0 degrees over five color pairs (red to blue,
  black to white, one channel moving, every channel moving, green to yellow); red to blue at 45
  degrees, unscaled and scaled; two three-color gradients at 90 degrees; centered path
  gradients, a circle and a rectangle, over three pairs.
- ``effects``: glow of 5, 10, 15, 20 and 30 points; an inner shadow in four directions; a
  reflection under a rectangle, an ellipse and a rounded rectangle.
- ``more``: soft edges of 5 and 15 points; circle path gradients whose focus is the top-left
  corner, a point low and left, and the right edge's middle.

Measured per case, in its region, as colors at 1 point steps along three lines (``PROFILES``):
across through the shape's middle (``h``), across a quarter of the way down it (``q``) and down
through its middle (``v``); each color is the pixel's under the point half a point past each
step, in points from the region's top-left gridline on screen. ``read`` writes
``tests/captures/shape_effects.tsv.gz`` (gzipped: about 7,000 colors a window).
"""

from __future__ import annotations

import gzip
import sys
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import EMU, Shape, add_pictures
from capture.picture_place import at

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "shape_effects"
OUTPUT = ROOT / "tests" / "captures" / "shape_effects.tsv.gz"
ZOOMS = (100,)
MARKERS = ("A1", "AJ50")
COLUMNS = ("window", "case", "region", "profile", "start", "colors")
FILL = "4472C4"
STARTS = ("B", "K", "T", "AC")
"""Each band's regions start in these columns, 8 columns wide with a spacer between."""
PROFILES = ("h", "q", "v")
NO_LINE = "<a:ln><a:noFill/></a:ln>"


@dataclass(frozen=True)
class Case:
    window: str
    name: str
    paint: str
    geometry: str = "rect"


def _stops(*colors: str, at_: tuple[int, ...] = ()) -> str:
    positions = at_ or tuple(round(100000 * k / (len(colors) - 1)) for k in range(len(colors)))
    return "".join(
        f'<a:gs pos="{p}"><a:srgbClr val="{c}"/></a:gs>'
        for p, c in zip(positions, colors, strict=True)
    )


def _linear(angle: int, scaled: bool, *colors: str) -> str:
    lin = f'<a:lin ang="{angle * 60000}" scaled="{int(scaled)}"/>'
    return (
        f'<a:gradFill rotWithShape="1"><a:gsLst>{_stops(*colors)}</a:gsLst>{lin}</a:gradFill>'
        + NO_LINE
    )


def _path(kind: str, focus: tuple[float, float], *colors: str) -> str:
    left, top = round(focus[0] * 100000), round(focus[1] * 100000)
    to = f'<a:fillToRect l="{left}" t="{top}" r="{100000 - left}" b="{100000 - top}"/>'
    stops = f"<a:gsLst>{_stops(*colors)}</a:gsLst>"
    return (f'<a:gradFill rotWithShape="1">{stops}<a:path path="{kind}">{to}</a:path>'
            f"</a:gradFill>{NO_LINE}")  # fmt: skip


def _effect(element: str) -> str:
    solid = f'<a:solidFill><a:srgbClr val="{FILL}"/></a:solidFill>'
    return f"{solid}{NO_LINE}<a:effectLst>{element}</a:effectLst>"


def _glow(radius: float) -> str:
    color = '<a:srgbClr val="FFC000"><a:alpha val="60000"/></a:srgbClr>'
    return _effect(f'<a:glow rad="{round(radius * EMU)}">{color}</a:glow>')


def _inner(blur: float, distance: float, direction: int) -> str:
    return _effect(f'<a:innerShdw blurRad="{round(blur * EMU)}" dist="{round(distance * EMU)}" '
                   f'dir="{direction * 60000}"><a:srgbClr val="000000"><a:alpha val="50000"/>'
                   "</a:srgbClr></a:innerShdw>")  # fmt: skip


def _reflection(end: float, distance: float) -> str:
    return _effect(f'<a:reflection blurRad="{round(0.5 * EMU)}" stA="50000" stPos="0" endA="300" '
                   f'endPos="{round(end * 100000)}" dist="{round(distance * EMU)}" dir="5400000" '
                   'sy="-100000" algn="bl" rotWithShape="0"/>')  # fmt: skip


def _cases() -> list[Case]:
    pairs = (("red to blue", "FF0000", "0000FF"), ("black to white", "000000", "FFFFFF"),
             ("one channel", "00FF00", "00FFFF"), ("every channel", "FFC000", FILL),
             ("green to yellow", "70AD47", "FFFF00"))  # fmt: skip
    found = [Case("gradients", f"linear 0 {name}", _linear(0, False, a, b)) for name, a, b in pairs]
    found += [
        Case("gradients", "linear 45", _linear(45, False, "FF0000", "0000FF")),
        Case("gradients", "linear 45 scaled", _linear(45, True, "FF0000", "0000FF")),
        Case("gradients", "linear 90 three", _linear(90, False, "FF0000", "FFFF00", "0000FF")),
        Case("gradients", "linear 90 three dark", _linear(90, False, "000000", "C00000", "FFFFFF")),
        Case("gradients", "circle red to blue", _path("circle", (0.5, 0.5), "FF0000", "0000FF")),
        Case("gradients", "rect every channel", _path("rect", (0.5, 0.5), "FFC000", FILL)),
        Case("gradients", "circle black to white", _path("circle", (0.5, 0.5), "000000", "FFFFFF")),
    ]
    found += [Case("effects", f"glow {r}", _glow(r)) for r in (5, 10, 15, 20, 30)]
    found += [Case("effects", f"inner {d}", _inner(5, 4, d)) for d in (0, 90, 135, 270)]
    found += [
        Case("effects", "reflection rect", _reflection(0.55, 0)),
        Case("effects", "reflection ellipse", _reflection(0.55, 0), "ellipse"),
        Case("effects", "reflection roundRect", _reflection(0.9, 4), "roundRect"),
    ]
    found += [Case("more", f"soft {r}", _effect(f'<a:softEdge rad="{r * EMU}"/>')) for r in (5, 15)]
    found += [
        Case("more", f"focus {name}", _path("circle", focus, "FF0000", "0000FF"))
        for name, focus in (("top left", (0.0, 0.0)), ("low left", (0.25, 0.75)),
                            ("right", (1.0, 0.5)))
    ]  # fmt: skip
    return found


CASES = tuple(_cases())
WINDOWS = ("gradients", "effects", "more")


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
    """A window's ``k``-th scan region: four a band of 15 rows, bands 16 rows apart from row 2."""
    column, row = STARTS[k % 4], 2 + 16 * (k // 4)
    return f"{column}{row}", f"{_letter(column, 7)}{row + 14}"


def _shape_cells(k: int) -> tuple[str, str]:
    """The shape's corners in region ``k``: 4 columns by 4 rows from its third column, fifth row."""
    first, _ = region(k)
    column, row = first.rstrip("0123456789"), int(first.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
    return f"{_letter(column, 2)}{row + 4}", f"{_letter(column, 6)}{row + 8}"


def shapes(window: str) -> list[Shape]:
    placed = []
    for k, case in enumerate(_of(window)):
        start, end = _shape_cells(k)
        placed.append(Shape("twoCell", at(start), at(end), geometry=case.geometry,
                            paint=case.paint, name=case.name))  # fmt: skip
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
    """The workbooks ``shape_effects_<window>.xlsx`` in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"shape_effects_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Every case's three profiles: colors at 1 point steps from the region's gridlines."""
    from capture.picture_place import _gridline

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    records = []
    for k, case in enumerate(_of(window)):
        first, last = region(k)
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]
        width, height = (right - left) / scale, (bottom - top) / scale
        # The shape's rows, in points from the region's top: rows 5 to 8 of 15 at 15 pt.
        shape_top, shape_bottom = 4 * 15.0, 8 * 15.0
        middle_x = width * (2 + 6) / 16  # columns 3 to 6 of 8: its middle is half way
        lines = {
            "h": ((0.0, (shape_top + shape_bottom) / 2), (1.0, 0.0), int(width)),
            "q": ((0.0, shape_top + (shape_bottom - shape_top) / 4), (1.0, 0.0), int(width)),
            "v": ((middle_x, 0.0), (0.0, 1.0), int(height)),
        }
        for profile, ((sx, sy), (dx, dy), count) in lines.items():
            colors = []
            for n in range(count):
                px = left + int((sx + dx * (n + 0.5)) * scale)
                py = top + int((sy + dy * (n + 0.5)) * scale)
                colors.append("".join(f"{c:02X}" for c in cap.image.pixel(px, py)[:3]))
            records.append({
                "window": window, "case": case.name, "region": f"{first}:{last}",
                "profile": profile, "start": f"{round(x0 + sx, 3):g},{round(y0 + sy, 3):g}",
                "colors": ",".join(colors),
            })  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=measured(window), out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"shape_effects_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``shape_effects.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: shape_effects\n" + "\t".join(COLUMNS) + "\n")
    lines += ["\t".join(r.get(c, "") for c in COLUMNS) + "\n" for r in records]
    with open(OUTPUT, "wb") as raw, gzip.GzipFile(fileobj=raw, mode="wb", mtime=0) as out:
        out.write("".join(lines).encode("utf-8"))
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
