"""The capture suite ``smartart`` (SmartArt diagrams drawn from Excel's saved drawing, §4.22),
without Excel.

The workbook is the copy Excel for Windows saved with the six diagrams
(``tests/files/excel_smartart.xlsx``); both platforms' captures show it opened. Each shape of its
saved drawing is drawn by the layout (``RenderedSheet.shapes``) and compared with what the capture
measured of it: the box of its fill's color, and the lines of its text's ink, in
``tests/captures/smartart.tsv`` (Excel for Mac) and ``tests/captures/windows/smartart.tsv``
(Excel for Windows).
"""

import csv
import math
import statistics

import pytest
from capture import smartart as suite

import sheetmosaic
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "smartart.tsv",
}
EDGE = {"mac": 1.0, "windows": 0.9}
"""The largest distance of a filled shape's edge from Excel's, in points, by platform. On Windows
the median is 0.47 and 90% are within 0.81 (Excel snaps each edge to a device pixel, 0.75); on
the Mac the median is 0.45 (a device pixel above or left, as the Mac draws a box) and the
largest 0.92, at a turned arrow's anti-aliased edge. Beyond the bound, ``OUTLIERS``."""
BASELINE = {"mac": 1.5, "windows": 0.75}
"""The largest distance of a line's baseline from the bottom of its capitals' ink, in points.
SmartArt's text is spaced at 90% of a line (``spacing``, approximated and reported): on Windows
every line lies within 0.71 (median 0.64); on the Mac, whose diagrams Excel lays out again,
within 1.46 (median 0.91), the lines drawn lower than Excel's."""
OUTLIERS = {
    ("windows", "process", 1): 1.2,
    ("windows", "process", 3): 1.2,
}
"""Shapes with an edge beyond ``EDGE``, each with its own bound: the process's arrows, whose
heads' points Excel draws anti-aliased lighter than the measure takes (1.14 points inside)."""
KNOWN: dict[tuple[str, str, int, str], str] = {
    **{(platform, "venn", k, side): "inside another circle: the color differs there"
       for platform in ("mac", "windows")
       for k, side in ((0, "bottom"), (1, "left"), (2, "right"))},
    **{("mac", "block list", k, side): "Excel for Mac stretches a list to its wider frame"
       for k in range(5) for side in ("left", "top", "right", "bottom", "text")},
    **{("mac", "process", k, side): "Excel for Mac stretches a process to its wider frame"
       for k in range(5) for side in ("left", "top", "right", "bottom", "text")},
    ("mac", "venn", 0, "text"): "the measure finds a second band where the circles overlap",
}  # fmt: skip
"""Edges and text the comparison leaves out: (platform, case, shape, side or ``text``) and why.
Excel for Mac, whose columns make the frame wider (264 points against Windows' 240), lays each
diagram out again for its frame: a cycle, an org chart, a Venn diagram and picture blocks at their
size and centered, as the layout draws the saved drawing; a list and a process stretched across
the frame, their shapes 1.1 times as wide and spread, which the layout does not do."""


def captured(platform):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


@pytest.fixture(scope="module")
def frames():
    return suite.diagrams()


def laid(platform):
    return sheetmosaic.read(suite.MADE, platform=platform, ref="A1:V31").layout("excel")


def drawn_for(rendered, frame):
    """The layout's draws of a frame's saved shapes, in the saved drawing's order."""
    origin = frame.anchor.from_
    mine = [
        d for d in rendered.shapes
        if d.shape._diagram is not None
        and (d.shape.anchor.from_.column, d.shape.anchor.from_.row) == (origin.column, origin.row)
    ]  # fmt: skip
    out = []
    for saved in frame.diagram.shapes:
        box = tuple(v / 12700 for v in saved.box)
        out.append(next((d for d in mine if d.shape._diagram == box), None))
    return out


def _points(draw):
    """The draw's outline's points on the sheet: its path, flipped and turned with the shape."""
    cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
    turn = math.radians(draw.rotation)
    out = []
    for part in draw.parts:
        at = (0.0, 0.0)
        for command, values in part.path:
            if command in ("move", "line"):
                found = [values]
            elif command == "cubic":
                (x1, y1, x2, y2, x3, y3), (x0, y0) = values, at
                found = []
                for k in range(1, 9):
                    t = k / 8
                    a, b, c, d = (1 - t) ** 3, 3 * (1 - t) ** 2 * t, 3 * (1 - t) * t**2, t**3
                    found.append(
                        (a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3)
                    )
            else:
                continue
            for x, y in found:
                at = (x, y)
                x, y = (-x if draw.flip_h else x), (-y if draw.flip_v else y)
                out.append((cx + x * math.cos(turn) - y * math.sin(turn),
                            cy + x * math.sin(turn) + y * math.cos(turn)))  # fmt: skip
    return out


def fill_box(draw):
    """Where the draw's fill shows: its path's extent, less half an outline of another color."""
    points = _points(draw)
    xs, ys = [x for x, _ in points], [y for _, y in points]
    left, top, right, bottom = min(xs), min(ys), max(xs), max(ys)
    part = draw.parts[0]
    line = part.line
    fill = part.fill
    if line is not None and getattr(fill, "color", None) != line.paint.color:
        inset = line.width / 2
        left, top, right, bottom = left + inset, top + inset, right - inset, bottom - inset
    return left, top, right, bottom


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_saved_shape_is_drawn_unreported(frames, platform):
    rendered = laid(platform)
    for case, frame in frames:
        missing = [k for k, d in enumerate(drawn_for(rendered, frame)) if d is None]
        assert missing == [], (case.name, missing)
    codes = {n.code for n in rendered.notices}
    assert not codes & {"drawing.other", "drawing.shape"}, codes


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_smartart_shapes_and_text_lie_where_excel_draws_them(frames, platform):
    rendered = laid(platform)
    rows = {(r["case"], int(r["shape"])): r for r in captured(platform)}
    edges, baselines, known = [], [], 0
    for case, frame in frames:
        for k, draw in enumerate(drawn_for(rendered, frame)):
            row = rows[(case.name, k)]
            if not row["left"]:
                continue  # no fill to see
            got = fill_box(draw)
            want = tuple(float(row[c]) for c in ("left", "top", "right", "bottom"))
            for side, g, w in zip(("left", "top", "right", "bottom"), got, want, strict=True):
                if (platform, case.name, k, side) in KNOWN:
                    known += 1
                    continue
                edges.append(abs(w - g))
                bound = OUTLIERS.get((platform, case.name, k), EDGE[platform])
                assert abs(w - g) <= bound, (case.name, k, side, g, w)
            if (platform, case.name, k, "text") in KNOWN:
                known += 1
                continue
            ink = [tuple(map(float, x.split(","))) for x in row["lines"].split(";") if x]
            lines = draw.text.lines if draw.text is not None else ()
            assert len(lines) == len(ink), (case.name, k, len(lines), len(ink))
            cy = draw.top + draw.height / 2
            for line, (_, _, _, bottom) in zip(lines, ink, strict=True):
                baselines.append(abs(cy + line.baseline - bottom))
                assert abs(cy + line.baseline - bottom) <= BASELINE[platform], (case.name, k)
    REPORT[f"smartart ({platform})"] = (
        f"smartart, Excel for {'Mac' if platform == 'mac' else 'Windows'}: six diagrams, "
        f"{len(edges)} fill edges within {max(edges):.2f} pt (median "
        f"{statistics.median(edges):.2f}), {len(baselines)} text lines' baselines within "
        f"{max(baselines):.2f} pt (median {statistics.median(baselines):.2f}); {known} edges "
        f"or texts left out (KNOWN)"
    )
