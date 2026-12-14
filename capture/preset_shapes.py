"""Capture how Excel draws every preset shape, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.preset_shapes run
    uv run --group capture python -m capture.preset_shapes read      # the saved captures again
    uv run --group capture python -m capture.preset_shapes build PATH  # the workbooks only

Each of Ecma's 186 presets (xlio's ``presets.shape_names``) at its default adjust values in an
absolutely anchored box of 80 by 100 pt, 17 to a row and 120 pt apart, in two looks: ``fill``
(solid black, no outline) and ``line`` (no fill, a 2 pt black outline), each look over two
windows (``fill_1``, ``fill_2``, ``line_1``, ``line_2``) so that Excel for Windows' smaller
window holds them; ``adjusted``: presets whose guides clamp or branch on their adjust values,
filled, at other values than their defaults (``ADJUSTED``); and ``colors``: the presets whose
paths darken or lighten the fill (``SHADED``), each in every fill of ``COLORS``.

Each shape's region, its box and 8 pt around it, is kept whole: every row of device pixels, as
luma in 16 levels, run-length encoded (``F*12``), and in the window ``colors`` as ``RRGGBB`` too
(``rgb``). The box's corner is in the region's device pixels, from the gridlines nearest it on
screen: the nearest column's left gridline, found along row 1, and the nearest row's top
gridline, found down column ``LINES`` (both clear of every shape), plus the box's distance from that
gridline in Excel's geometry at the grid's scale. The region's gridline columns
and rows are listed (``grid_x``, ``grid_y``), so that a reader can tell a gridline from a
shape's edge. The markers (``MARKERS``) lie off the headings and outside every region. ``read``
writes ``tests/captures/preset_shapes.tsv.gz``.
"""

from __future__ import annotations

import gzip
import sys
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import EMU, Shape, add_pictures

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "preset_shapes"
OUTPUT = ROOT / "tests" / "captures" / "preset_shapes.tsv.gz"
ZOOMS = (100,)
MARKERS = ("B53", "AN2")
"""Below and right of every shape's region, off the headings, far apart both ways."""
LINES = "AK"
"""A column right of every shape, whose cells' top gridlines give each row's on screen."""
LAST_ROW = 52
BOX = (80.0, 100.0)
STEP = (100.0, 120.0)
"""Where each box starts from the one before it, across and down, in points."""
ORIGIN = (20.0, 20.0)
"""The first box's corner, in points from A1's."""
ACROSS = 17
MARGIN = 8.0
COLUMNS = ("window", "shape", "look", "adjust", "fill", "left", "top", "box_x", "box_y",
           "scale_x", "scale_y", "grid_x", "grid_y", "row", "luma", "rgb")  # fmt: skip
SHADED = ("bevel", "cube", "can", "foldedCorner", "actionButtonHome", "actionButtonInformation")
"""Presets whose paths take the fill darkened or lightened: between them every fill mode
(``bevel`` all four, ``actionButtonInformation`` darken and lighten)."""
COLORS = ("FF0000", "0000FF", "00B050", "808080", "FFC000", "FFFFFF", "7F3F00", "accent1")
"""The window ``colors``' fills: primaries, a mid gray, a light and a dark color, white, and the
theme's first accent (``a:schemeClr``, 4F81BD in the theme openpyxl writes)."""
ADJUSTED: tuple[tuple[str, tuple[tuple[str, int], ...]], ...] = (
    ("roundRect", (("adj", 50000),)),
    ("roundRect", (("adj", 0),)),
    ("rightArrow", (("adj1", 80000), ("adj2", 20000))),
    ("rightArrow", (("adj1", 20000), ("adj2", 90000))),
    ("star5", (("adj", 10000), ("hf", 105146), ("vf", 110557))),
    ("donut", (("adj", 45000),)),
    ("chevron", (("adj", 90000),)),
    ("trapezoid", (("adj", 70000),)),
    ("parallelogram", (("adj", 70000),)),
    ("can", (("adj", 45000),)),
    ("cube", (("adj", 60000),)),
    ("bevel", (("adj", 40000),)),
    ("pie", (("adj1", 0), ("adj2", 16200000))),
    ("arc", (("adj1", 10800000), ("adj2", 0))),
    ("blockArc", (("adj1", 10800000), ("adj2", 0), ("adj3", 10000))),
    ("wedgeRectCallout", (("adj1", 60000), ("adj2", 70000))),
    ("wedgeEllipseCallout", (("adj1", -70000), ("adj2", -60000))),
    ("borderCallout1", (("adj1", 50000), ("adj2", -10000), ("adj3", 120000), ("adj4", 50000))),
    ("leftRightArrow", (("adj1", 100000), ("adj2", 10000))),
    ("upDownArrow", (("adj1", 30000), ("adj2", 80000))),
    ("snip2SameRect", (("adj1", 40000), ("adj2", 20000))),
    ("round2DiagRect", (("adj1", 50000), ("adj2", 10000))),
    ("plaque", (("adj", 40000),)),
    ("frame", (("adj1", 40000),)),
    ("halfFrame", (("adj1", 60000), ("adj2", 10000))),
    ("mathMinus", (("adj1", 40000),)),
    ("moon", (("adj", 87500),)),
    ("smileyFace", (("adj", -4653),)),
)
"""Presets at adjust values other than their defaults: clamped (``pin``), branching (``?:``) or
far from the default."""


NAMES = (
    "accentBorderCallout1", "accentBorderCallout2", "accentBorderCallout3", "accentCallout1",
    "accentCallout2", "accentCallout3", "actionButtonBackPrevious", "actionButtonBeginning",
    "actionButtonBlank", "actionButtonDocument", "actionButtonEnd", "actionButtonForwardNext",
    "actionButtonHelp", "actionButtonHome", "actionButtonInformation", "actionButtonMovie",
    "actionButtonReturn", "actionButtonSound", "arc", "bentArrow", "bentConnector2",
    "bentConnector3", "bentConnector4", "bentConnector5", "bentUpArrow", "bevel", "blockArc",
    "borderCallout1", "borderCallout2", "borderCallout3", "bracePair", "bracketPair",
    "callout1", "callout2", "callout3", "can", "chartPlus", "chartStar", "chartX", "chevron",
    "chord", "circularArrow", "cloud", "cloudCallout", "corner", "cornerTabs", "cube",
    "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5",
    "curvedDownArrow", "curvedLeftArrow", "curvedRightArrow", "curvedUpArrow", "decagon",
    "diagStripe", "diamond", "dodecagon", "donut", "doubleWave", "downArrow",
    "downArrowCallout", "ellipse", "ellipseRibbon", "ellipseRibbon2",
    "flowChartAlternateProcess", "flowChartCollate", "flowChartConnector", "flowChartDecision",
    "flowChartDelay", "flowChartDisplay", "flowChartDocument", "flowChartExtract",
    "flowChartInputOutput", "flowChartInternalStorage", "flowChartMagneticDisk",
    "flowChartMagneticDrum", "flowChartMagneticTape", "flowChartManualInput",
    "flowChartManualOperation", "flowChartMerge", "flowChartMultidocument",
    "flowChartOfflineStorage", "flowChartOffpageConnector", "flowChartOnlineStorage",
    "flowChartOr", "flowChartPredefinedProcess", "flowChartPreparation", "flowChartProcess",
    "flowChartPunchedCard", "flowChartPunchedTape", "flowChartSort", "flowChartSummingJunction",
    "flowChartTerminator", "foldedCorner", "frame", "funnel", "gear6", "gear9", "halfFrame",
    "heart", "heptagon", "hexagon", "homePlate", "horizontalScroll", "irregularSeal1",
    "irregularSeal2", "leftArrow", "leftArrowCallout", "leftBrace", "leftBracket",
    "leftCircularArrow", "leftRightArrow", "leftRightArrowCallout", "leftRightCircularArrow",
    "leftRightRibbon", "leftRightUpArrow", "leftUpArrow", "lightningBolt", "line", "lineInv",
    "mathDivide", "mathEqual", "mathMinus", "mathMultiply", "mathNotEqual", "mathPlus", "moon",
    "nonIsoscelesTrapezoid", "noSmoking", "notchedRightArrow", "octagon", "parallelogram",
    "pentagon", "pie", "pieWedge", "plaque", "plaqueTabs", "plus", "quadArrow",
    "quadArrowCallout", "rect", "ribbon", "ribbon2", "rightArrow", "rightArrowCallout",
    "rightBrace", "rightBracket", "round1Rect", "round2DiagRect", "round2SameRect", "roundRect",
    "rtTriangle", "smileyFace", "snip1Rect", "snip2DiagRect", "snip2SameRect", "snipRoundRect",
    "squareTabs", "star10", "star12", "star16", "star24", "star32", "star4", "star5", "star6",
    "star7", "star8", "straightConnector1", "stripedRightArrow", "sun", "swooshArrow",
    "teardrop", "trapezoid", "triangle", "upArrowCallout", "upDownArrow", "upDownArrowCallout",
    "uturnArrow", "verticalScroll", "wave", "wedgeEllipseCallout", "wedgeRectCallout",
    "wedgeRoundRectCallout",
)  # fmt: skip
"""Ecma's presets in xlio's order (``presets.shape_names``), written out so that the suite builds
with a release of xlio that does not list them."""


def _names() -> tuple[str, ...]:
    return NAMES


def cases(window: str) -> list[tuple[str, str, tuple[tuple[str, int], ...]]]:
    """Each shape of the window: its preset, look and adjust values, in place order."""
    names = _names()
    half = (len(names) + 1) // 2
    if window == "adjusted":
        return [(name, "fill", adjust) for name, adjust in ADJUSTED]
    if window == "colors":
        return [(name, "fill", ()) for _ in COLORS for name in SHADED]
    look, part = window.split("_")
    chosen = names[:half] if part == "1" else names[half:]
    return [(name, look, ()) for name in chosen]


def fill_color(window: str, k: int) -> str:
    """The ``k``-th shape's fill: ``RRGGBB``, ``accent1``, or ``""`` for none."""
    if window == "colors":
        return COLORS[k // len(SHADED)]
    return "000000" if cases(window)[k][1] == "fill" else ""


WINDOWS = ("fill_1", "fill_2", "line_1", "line_2", "adjusted", "colors")


def measured() -> tuple[str, ...]:
    """The cells whose geometry ``measure`` needs: row 1 to column ``LINES``, and ``LINES`` down."""
    from openpyxl.utils import column_index_from_string, get_column_letter

    last = column_index_from_string(LINES)
    return (*(f"{get_column_letter(c)}1" for c in range(2, last + 1)),
            *(f"{LINES}{r}" for r in range(2, LAST_ROW + 1)))  # fmt: skip


def place(k: int) -> tuple[float, float]:
    """The ``k``-th box's corner in points from A1's corner."""
    return ORIGIN[0] + STEP[0] * (k % ACROSS), ORIGIN[1] + STEP[1] * (k // ACROSS)


def shapes(window: str) -> list[Shape]:
    found = []
    for k, (name, look, adjust) in enumerate(cases(window)):
        x, y = place(k)
        color = fill_color(window, k)
        scheme = color == "accent1"
        found.append(Shape(
            "absolute", pos=(round(x * EMU), round(y * EMU)),
            ext=(round(BOX[0] * EMU), round(BOX[1] * EMU)),
            fill=color or None,
            line=(2 * EMU, "000000") if look == "line" else None,
            geometry=name, adjust=adjust, name=f"{name} {k}",
            paint=('<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
                   "<a:ln><a:noFill/></a:ln>") if scheme else None,
        ))  # fmt: skip
    return found


def fill(window: str) -> Any:
    def write(ws: Any) -> list[str]:
        return ["A1"]

    return write


def postprocess(window: str) -> Any:
    def edit(path: Path) -> None:
        add_pictures(path, shapes(window))

    return edit


def build(folder: Path) -> list[Path]:
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"preset_shapes_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def _runs(levels: list[str]) -> str:
    out: list[str] = []
    for level in levels:
        if out and out[-1].split("*")[0] == level:
            head, _, count = out[-1].partition("*")
            out[-1] = f"{head}*{int(count or 1) + 1}"
        else:
            out.append(level)
    return ",".join(out)


def _line(cap: Any, cell: str, axis: int) -> int:
    """The pixel column (``axis`` 0) or row (1) of ``cell``'s left or top gridline on screen."""
    from capture.screen.ink import nearest

    gray = {"grid": cap.gridline}
    if axis == 0:
        at, down = round(cap.edge(cell, "left")), round(cap.edge(cell, "cy"))
        found = [i for i in range(at - 4, at + 5)
                 if nearest(cap.image.pixel(i, down), gray, 20) == "grid"]  # fmt: skip
    else:
        at, across = round(cap.edge(cell, "top")), round(cap.edge(cell, "cx"))
        found = [j for j in range(at - 4, at + 5)
                 if nearest(cap.image.pixel(across, j), gray, 20) == "grid"]  # fmt: skip
    if not found:
        raise ValueError(f"no gridline at {cell}'s {'left' if axis == 0 else 'top'} edge")
    return min(found, key=lambda i: abs(i - at))


def _lines(cap: Any) -> tuple[list[tuple[float, int]], list[tuple[float, int]]]:
    """Each column's left and each row's top past A1 (whose edges are the headings'): its edge in
    points from A1's corner, and its gridline's pixel on screen."""
    from openpyxl.utils import column_index_from_string, get_column_letter

    origin = cap.geometry["A1"]
    tops = [f"{get_column_letter(c)}1" for c in range(2, column_index_from_string(LINES) + 1)]
    lefts = [f"{LINES}{r}" for r in range(2, LAST_ROW + 1)]
    columns = [(cap.geometry[c]["left"] - origin["left"], _line(cap, c, 0)) for c in tops]
    rows = [(cap.geometry[c]["top"] - origin["top"], _line(cap, c, 1)) for c in lefts]
    return columns, rows


def _corner(lines: list[tuple[float, int]], at: float, scale: float) -> float:
    """``at`` points from A1's corner in pixels, from the gridline nearest it."""
    edge, pixel = min(lines, key=lambda line: abs(line[0] - at))
    return pixel + (at - edge) * scale


def _hex(rgb: tuple[int, ...]) -> str:
    return "".join(f"{c:02X}" for c in rgb[:3])


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Each shape's region, a record a row of device pixels, as luma in 16 levels (hex), and in
    the window ``colors`` as ``RRGGBB``."""
    columns, rows = _lines(cap)
    scale = cap.grid.scale_x or cap.grid.scale
    scale_y = getattr(cap.grid, "scale_y", None) or scale
    records = []
    for k, (name, look, adjust) in enumerate(cases(window)):
        x, y = place(k)
        cx, cy = _corner(columns, x, scale), _corner(rows, y, scale_y)
        px0, py0 = round(cx - MARGIN * scale), round(cy - MARGIN * scale_y)
        px1 = round(cx + (BOX[0] + MARGIN) * scale)
        py1 = round(cy + (BOX[1] + MARGIN) * scale_y)
        written = ";".join(f"{a}={v}" for a, v in adjust)
        box = {
            "fill": fill_color(window, k),
            "box_x": f"{cx - px0:.3f}",
            "box_y": f"{cy - py0:.3f}",
            "scale_x": f"{scale:.5f}",
            "scale_y": f"{scale_y:.5f}",
            "grid_x": " ".join(str(p - px0) for _, p in columns if px0 <= p < px1),
            "grid_y": " ".join(str(p - py0) for _, p in rows if py0 <= p < py1),
        }
        for row in range(py0, py1):
            levels, colors = [], []
            for column in range(px0, px1):
                r, g, b = cap.image.pixel(column, row)[:3]
                levels.append(f"{round((0.2126 * r + 0.7152 * g + 0.0722 * b) / 17):X}")
                if window == "colors":
                    colors.append(_hex((r, g, b)))
            records.append({
                "window": window, "shape": name, "look": look, "adjust": written,
                "left": str(px0), "top": str(py0), **box, "row": str(row - py0),
                "luma": _runs(levels), "rgb": _runs(colors),
            })  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=["A1", *measured()], out=BUILD_DIR / window, markers=MARKERS,
                zooms=ZOOMS, name=f"preset_shapes_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``preset_shapes.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: preset_shapes\n" + "\t".join(COLUMNS) + "\n")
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
