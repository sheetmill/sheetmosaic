"""The capture suite ``preset_shapes`` (every preset shape as Excel draws it, §4.22), without Excel.

Each shape's outline is evaluated from Ecma's definitions (``_preset_geometry``) and compared with
the region the capture holds whole (``tests/captures/preset_shapes.tsv.gz`` for Excel for Mac,
``tests/captures/windows/preset_shapes.tsv.gz`` for Excel for Windows), its box where the layout
places it, measured from the gridline beside it, with its edges on whole device pixels:

- filled: Excel's coverage of each device pixel (from its luma) against the outline's exact
  coverage (nonzero winding, sub-rows, each path at its fill mode's shade of black), the sum of
  their differences over the outline's length: the mean distance between the two outlines in
  device pixels, within ``OFFSET``;
- outlined: each point along a stroked path lies in Excel's ink (a 2 pt line centered on it),
  all but ``MISSED`` of them;
- placed: each window's filled shapes lie, by the median displacement of their centroids, where
  the layout puts them (``PLACED``);
- shaded: each face of a shaded preset in the window ``colors`` is the color the layout gives it.
"""

import collections
import csv
import gzip
import math
import statistics

import pytest

pytest.importorskip("openpyxl")
import itertools

from capture import preset_shapes as suite

from sheetmosaic._preset_geometry import paths
from sheetmosaic._shape_draw import SHADES
from tests.capture_report import REPORT

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "preset_shapes.tsv.gz",
}
OFFSET = 0.5
"""Device pixels between the outlines: what rounding a box to whole pixels can cost an exact
outline, and what an antialiased edge can be judged to."""
MISSED = 0.02
"""The share of an outlined shape's path that may lie outside Excel's ink (its sharp corners,
where Excel's joins differ)."""
EDGE = 3
"""Device pixels at the region's edges where an outlined path's points are not judged."""
FEWEST = 20
"""The fewest points an outlined shape is judged by: a callout whose stroked path is only its
leader, which lies past the region, is not measured."""
ROWS = 4
NOMINAL = {"mac": 2.0, "windows": 4 / 3}
"""Device pixels a point at zoom 100: drawing objects land at this scale, while the grid located
from the markers is up to 0.14% off it on the Mac."""
PLACED = {"mac": (0.0, 0.0), "windows": (0.0, 0.0)}
"""Where each platform draws a shape's box, its edges snapped to device pixels, from where the
layout places it, in device pixels across and down, measured from the gridline beside each
shape."""
PLACEMENT = 0.25
"""Device pixels a window's median shift may lie from ``PLACED``."""
GRIDLINE = 3 / 15
"""How dark a gridline's pixel reads at most: a pixel no darker than this on a gridline listed
for the region, or beside it (a gridline is two device pixels wide on the Mac), is paper."""
OUTLIERS: dict[tuple[str, str, str], str] = {}
"""Shapes past the metric, each with its reason: measured and listed, not held to it."""


def test_the_suite_names_every_preset_in_xlios_order():
    import xlio.presets

    assert xlio.presets.shape_names() == suite.NAMES


def _rows(path):
    with gzip.open(path, "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        yield from csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE)


def _runs(text, value):
    found = []
    for run in text.split(","):
        level, _, count = run.partition("*")
        found.extend([value(level)] * int(count or 1))
    return found


def captured(platform):
    """Each shape's region outside the window ``colors``: how dark each pixel is (0 to 1), a
    gridline's pixel counted as paper, and its box's corner in the region's device pixels."""
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture for {platform} yet")
    regions = collections.defaultdict(list)
    corner = {}
    for row in _rows(path):
        if row["window"] == "colors":
            continue
        key = (row["window"], row["shape"], row["adjust"])
        levels = _runs(row["luma"], lambda level: 1 - int(level, 16) / 15)
        at = int(row["row"])
        if any(abs(at - int(g)) <= 1 for g in row["grid_y"].split()):
            levels = [0.0 if v <= GRIDLINE else v for v in levels]
        else:
            for g in row["grid_x"].split():
                for k in range(max(int(g) - 1, 0), min(int(g) + 2, len(levels))):
                    if levels[k] <= GRIDLINE:
                        levels[k] = 0.0
        regions[key].append(levels)
        corner[key] = (float(row["box_x"]), float(row["box_y"]))
    return regions, corner


def _polygons(found, sx, sy, dx, dy, steps=16):
    """Each subpath of each path as a polygon in device pixels from the region's corner."""
    out = []
    for path in found:
        rings, current = [], None
        for command, values in path.path:
            if command == "move":
                current = [(values[0], values[1])]
                rings.append(current)
            elif command == "line":
                current.append((values[0], values[1]))
            elif command == "cubic":
                x0, y0 = current[-1]
                for i in range(1, steps + 1):
                    t, s = i / steps, 1 - i / steps
                    current.append((
                        s**3 * x0 + 3 * s * s * t * values[0] + 3 * s * t * t * values[2]
                        + t**3 * values[4],
                        s**3 * y0 + 3 * s * s * t * values[1] + 3 * s * t * t * values[3]
                        + t**3 * values[5],
                    ))  # fmt: skip
        out.append((path, [[(dx + x * sx, dy + y * sy) for x, y in r] for r in rings]))
    return out


def _coverage(rings, width, height):
    """Each pixel's share inside the rings (nonzero winding), exact along each sub-row."""
    edges = [
        (x0, y0, x1, y1, 1 if y1 > y0 else -1)
        for ring in rings
        for (x0, y0), (x1, y1) in zip(ring, ring[1:] + ring[:1], strict=True)
        if y0 != y1
    ]
    grid = [[0.0] * width for _ in range(height)]
    for row in range(height):
        for sub in range(ROWS):
            y = row + (sub + 0.5) / ROWS
            crossings = sorted((x0 + (y - y0) * (x1 - x0) / (y1 - y0), w)
                               for x0, y0, x1, y1, w in edges
                               if min(y0, y1) <= y < max(y0, y1))  # fmt: skip
            winding = 0
            for (x, w), (nxt, _) in itertools.pairwise(crossings):
                winding += w
                if winding == 0 or nxt <= x:
                    continue
                a, b = max(x, 0.0), min(nxt, float(width))
                k = int(a)
                while k < b and k < width:
                    grid[row][k] += (min(b, k + 1) - max(a, k)) / ROWS
                    k += 1
    return grid


def _length(rings):
    return sum(
        math.dist(p, q) for ring in rings for p, q in zip(ring, ring[1:] + ring[:1], strict=False)
    )


def _centroid(grid):
    total = sum(map(sum, grid)) or 1.0
    cx = sum(v * (x + 0.5) for row in grid for x, v in enumerate(row)) / total
    cy = sum(v * (y + 0.5) for y, row in enumerate(grid) for v in row) / total
    return cx, cy


def snapped(bx, by, platform):
    """The box's center in the region's device pixels and its scale across and down: its edges
    on whole device pixels, as Excel snaps them (``ARCHITECTURE.md`` §4.22), each moved by
    ``PLACED``; the paths are in points from the center."""
    scale = NOMINAL[platform]
    dx, dy = PLACED[platform]
    left, top = round(bx) + dx, round(by) + dy
    right, bottom = round(bx + suite.BOX[0] * scale) + dx, round(by + suite.BOX[1] * scale) + dy
    return ((left + right) / 2, (top + bottom) / 2,
            (right - left) / suite.BOX[0], (bottom - top) / suite.BOX[1])  # fmt: skip


_COMPARED = {}


def compared(platform):
    """Each filled shape's outline offset and each outlined shape's missed share (worked out
    once a platform: two tests read it)."""
    if platform not in _COMPARED:
        _COMPARED[platform] = _compare(platform)
    return _COMPARED[platform]


def _compare(platform):
    regions, corners = captured(platform)
    predicted = {}
    for key, (bx, by) in corners.items():
        window, name, adjust = key
        look = "line" if window.startswith("line") else "fill"
        written = tuple((a, f"val {v}") for a, v in (p.split("=") for p in adjust.split(";") if p))
        cx, cy, sx, sy = snapped(bx, by, platform)
        predicted[key] = (look, paths(name, *suite.BOX, written), cx, cy, sx, sy)
    shifts = collections.defaultdict(list)
    shaded = {}
    for key, (look, found, cx, cy, sx, sy) in predicted.items():
        if look == "fill":
            grid = regions[key]
            mine = shaded[key] = _shaded(found, sx, sy, cx, cy, len(grid[0]), len(grid))
            (ax, ay), (mx, my) = _centroid(grid), _centroid(mine)
            shifts[key[0]].append((ax - mx, ay - my))
    shift = {w: (statistics.median(s[0] for s in found), statistics.median(s[1] for s in found))
             for w, found in shifts.items()}  # fmt: skip
    results = {}
    for key, (look, found, cx, cy, sx, sy) in predicted.items():
        grid = regions[key]
        if look == "fill":
            moved = _rings(found, sx, sy, cx, cy)
            mine = shaded[key]
            difference = sum(
                abs(a - b)
                for r1, r2 in zip(grid, mine, strict=False)
                for a, b in zip(r1, r2, strict=False)
            )
            results[key] = difference / max(_length(moved), 1.0)
        else:
            points = _along(found, sx, sy, cx, cy, 1.5)
            # a callout's leader reaches past the region kept, where there is no evidence either
            # way, nor within a line's width of the region's edge
            height, width = len(grid) - EDGE, len(grid[0]) - EDGE
            inside = [grid[int(py)][int(px)] >= 0.5 for px, py in points
                      if EDGE <= py < height and EDGE <= px < width]  # fmt: skip
            if len(inside) >= FEWEST:
                results[key] = 1 - sum(inside) / len(inside)
    return results, shift


def _black(mode):
    """How light a black fill draws in this fill mode, as the layout shades it (0 to 1)."""
    toward, share = SHADES.get(mode, (0.0, 1.0))
    return toward * (1 - share)


def _shaded(found, sx, sy, cx, cy, width, height):
    """How dark each pixel draws: the filled paths in order, each at its mode's shade."""
    grid = [[0.0] * width for _ in range(height)]
    for path in found:
        if path.fill == "none":
            continue
        shade = 1 - _black(path.fill)
        rings = [r for _, rs in _polygons([path], sx, sy, cx, cy) for r in rs]
        covered = _coverage(rings, width, height)
        for row, cover in zip(grid, covered, strict=True):
            for k, share in enumerate(cover):
                if share:
                    row[k] = row[k] * (1 - share) + shade * share
    return grid


def _along(found, sx, sy, cx, cy, end):
    """Points every device pixel along the stroked paths, but within ``end`` device pixels of an
    open subpath's two ends (where Excel's flat caps end the line)."""
    points = []
    for path in found:
        if not path.stroke:
            continue
        closed = [command == "close" for command, _ in path.path]
        rings = [r for _, rs in _polygons([path], sx, sy, cx, cy) for r in rs]
        is_closed = iter(_closures(path.path))
        for ring in rings:
            shut = next(is_closed, False)
            line = ring + ring[:1] if shut else ring
            total = sum(math.dist(p, q) for p, q in itertools.pairwise(line))
            walked = 0.0
            for p, q in itertools.pairwise(line):
                length = math.dist(p, q)
                steps = max(1, int(length))
                for i in range(steps):
                    t = i / steps
                    at = walked + t * length
                    if shut or end <= at <= total - end:
                        points.append((p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])))
                walked += length
        del closed
    return points


def _closures(path):
    """Whether each subpath of a path is closed, in order."""
    found = []
    for command, _ in path:
        if command == "move":
            found.append(False)
        elif command == "close" and found:
            found[-1] = True
    return found


def _rings(found, sx, sy, cx, cy, stroked=False):
    """The paths' subpaths in device pixels: the filled ones, or the stroked ones."""
    chosen = [p for p in found if (p.stroke if stroked else p.fill != "none")]
    return [r for _, rs in _polygons(chosen, sx, sy, cx, cy) for r in rs]


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_every_preset_draws_its_outline_as_excel_draws_it(platform):
    found, _ = compared(platform)
    held = {k: v for k, v in found.items() if (platform, k[1], k[2]) not in OUTLIERS}
    fills = {k: v for k, v in held.items() if not k[0].startswith("line")}
    lines = {k: v for k, v in held.items() if k[0].startswith("line")}
    over = {k: round(v, 3) for k, v in fills.items() if v > OFFSET}
    missed = {k: round(v, 3) for k, v in lines.items() if v > MISSED}
    assert not over, over
    assert not missed, missed
    ordered = sorted(fills.values())
    unmeasured = len(suite.NAMES) - len(lines)  # line_1 and line_2 hold each preset once
    REPORT[f"preset_shapes ({platform})"] = (
        f"preset_shapes, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(fills)} "
        f"filled shapes within {OFFSET} device px (median {ordered[len(ordered) // 2]:.2f}, "
        f"largest {ordered[-1]:.2f}), {len(lines)} outlined on Excel's ink, {unmeasured} not "
        f"measured (a callout whose only stroked path is its leader, past the region kept); "
        f"{sum(k[0] == platform for k in OUTLIERS)} named outliers"
    )


def _rgb(text):
    return tuple(int(text[k : k + 2], 16) for k in (0, 2, 4))


def faces(platform):
    """Each face of each shape of the window ``colors``, as Excel draws it: the median color of
    the pixels a path alone covers wholly, three device pixels in from its edges, keyed by the
    shape's place and the path's index."""
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture for {platform} yet")
    regions, corners = collections.defaultdict(list), {}
    for row in _rows(path):
        if row["window"] == "colors":
            key = (row["shape"], row["fill"])
            regions[key].append(_runs(row["rgb"], _rgb))
            corners[key] = (float(row["box_x"]), float(row["box_y"]))
    found = {}
    for (name, fill), grid in regions.items():
        cx, cy, sx, sy = snapped(*corners[(name, fill)], platform)
        parts = paths(name, *suite.BOX, ())
        height, width = len(grid), len(grid[0])
        cover = [None if p.fill == "none" else
                 _coverage([r for _, rs in _polygons([p], sx, sy, cx, cy) for r in rs],
                           width, height) for p in parts]  # fmt: skip
        owner = [[None] * width for _ in range(height)]
        for y, x in itertools.product(range(height), range(width)):
            top = next((i for i in reversed(range(len(parts)))
                        if cover[i] is not None and cover[i][y][x] > 0), None)  # fmt: skip
            if top is not None and cover[top][y][x] >= 0.999:
                owner[y][x] = top
        for i, part in enumerate(parts):
            near = [(a, b) for a in (-3, 0, 3) for b in (-3, 0, 3)]
            inside = [grid[y][x] for y in range(3, height - 3) for x in range(3, width - 3)
                      if all(owner[y + a][x + b] == i for a, b in near)]  # fmt: skip
            if part.fill != "none" and inside:
                found[(name, fill, i)] = "".join(
                    f"{int(statistics.median(c[k] for c in inside)):02X}" for k in range(3)
                )
    return found


@pytest.fixture(scope="module")
def colored(tmp_path_factory):
    """The layout's fill of each path of each shape of the window ``colors``, keyed as ``faces``."""
    import sheetmosaic

    folder = tmp_path_factory.mktemp("preset_colors")
    built = dict(zip(suite.WINDOWS, suite.build(folder), strict=True))
    rendered = sheetmosaic.read(built["colors"], ref="A1:AJ50").layout("excel")
    cases = suite.cases("colors")
    assert len(rendered.shapes) == len(cases)
    return {(name, suite.fill_color("colors", k), i): part.fill.color
            for k, ((name, _, _), draw) in enumerate(zip(cases, rendered.shapes, strict=True))
            for i, part in enumerate(draw.parts) if part.fill is not None}  # fmt: skip


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_fill_mode_shades_a_face_as_excel_does(platform, colored):
    excel = faces(platform)
    assert len(excel) >= 6 * len(suite.COLORS) * 2
    differ = {key: (excel[key], colored[key]) for key in excel if excel[key] != colored[key]}
    assert not differ, differ
    REPORT[f"preset_shapes faces ({platform})"] = (
        f"preset_shapes, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(excel)} "
        f"faces of {len(suite.SHADED)} shaded presets in {len(suite.COLORS)} fills, each the "
        "layout's color exactly"
    )


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_window_lands_where_the_layout_places_it(platform):
    _, shift = compared(platform)
    expected = PLACED[platform]
    off = {w: tuple(round(v, 3) for v in s) for w, s in shift.items()
           if max(abs(a - b) for a, b in zip(s, expected, strict=True)) > PLACEMENT}  # fmt: skip
    assert not off, off
    REPORT[f"preset_shapes placement ({platform})"] = (
        f"preset_shapes, Excel for {'Mac' if platform == 'mac' else 'Windows'}: every window's "
        f"shapes within {PLACEMENT} device px of {expected} from where the layout places them "
        f"(medians {', '.join(f'{s[0]:+.2f},{s[1]:+.2f}' for s in shift.values())})"
    )
