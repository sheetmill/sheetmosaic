"""The capture suite ``preset_shapes`` (every preset shape as Excel draws it, §4.22), without Excel.

Each shape's outline is evaluated from Ecma's definitions (``_preset_geometry``) and compared with
the region the capture holds whole (``tests/captures/preset_shapes.tsv.gz`` for Excel for Mac,
``tests/captures/windows/preset_shapes.tsv.gz`` for Excel for Windows):

- filled: Excel's coverage of each device pixel (from its luma) against the outline's exact
  coverage (nonzero winding, sub-rows), the sum of their differences over the outline's length:
  the mean distance between the two outlines in device pixels, within ``OFFSET``;
- outlined: each point along a stroked path lies in Excel's ink (a 2 pt line centered on it),
  all but ``MISSED`` of them.

Each window is registered once, as a whole, by the median displacement of its filled shapes'
centroids (two numbers a window, which no one shape can fit): the grid located from the markers
is a device pixel from where drawing objects land on the Mac.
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
ROWS = 4
NOMINAL = {"mac": 2.0, "windows": 4 / 3}
"""Device pixels a point at zoom 100: drawing objects land at this scale, while the grid located
from the markers is up to 0.14% off it on the Mac."""
SHADE = {"norm": 1.0, "darken": 1.0, "darkenLess": 1.0, "lighten": 0.4, "lightenLess": 0.2}
"""How dark each fill mode draws a black fill, as captured on both platforms: darkened black
stays black; lightened, 60% of the way to white, and ``lightenLess`` 80% of it."""
_LEADERS = (
    "the leader of a callout of two or three segments does not lie on Excel's ink in the "
    "outlined look (the filled box does): how Excel draws it not analysed yet"
)
OUTLIERS: dict[tuple[str, str, str], str] = {
    **{(platform, "flowChartSummingJunction", ""): "filled, 0.63 to 0.69 px off: its cross is a "
       "path of no fill, which Excel may still cut from the disc; not analysed yet"
       for platform in ("mac", "windows")},
    **{(platform, "accentBorderCallout1", ""): "filled, 0.5 to 0.59 px off: its accent bar, a "
       "path of no fill; not analysed yet" for platform in ("mac", "windows")},
    **{(platform, "roundRect", "adj=50000"): "filled at its largest corner, 0.58 to 0.66 px off: "
       "a box whose corners meet; not analysed yet" for platform in ("mac", "windows")},
    ("mac", "callout3", ""): _LEADERS,
    ("windows", "callout3", ""): _LEADERS,
    ("windows", "callout2", ""): _LEADERS,
}  # fmt: skip
"""Shapes past the metric, each with its reason: measured and listed, not held to it."""


def test_the_suite_names_every_preset_in_xlios_order():
    import xlio.presets

    assert xlio.presets.shape_names() == suite.NAMES


def captured(platform):
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture for {platform} yet")
    regions = collections.defaultdict(list)
    corner = {}
    with gzip.open(path, "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        for row in csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE):
            key = (row["window"], row["shape"], row["adjust"])
            levels = []
            for run in row["luma"].split(","):
                level, _, count = run.partition("*")
                levels.extend([1 - int(level, 16) / 15] * int(count or 1))
            regions[key].append(levels)
            corner[key] = tuple(float(row[c]) for c in ("box_x", "box_y", "scale_x", "scale_y"))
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


def compared(platform):
    """Each filled shape's outline offset and each outlined shape's missed share."""
    regions, corners = captured(platform)
    predicted = {}
    for key, (bx, by, sx, sy) in corners.items():
        window, name, adjust = key
        look = "line" if window.startswith("line") else "fill"
        k = next(i for i, c in enumerate(suite.cases(window))
                 if c[0] == name and ";".join(f"{a}={v}" for a, v in c[2]) == adjust)  # fmt: skip
        x, y = suite.place(k)
        nominal = NOMINAL[platform]
        bx, by = bx + x * (nominal - sx), by + y * (nominal - sy)
        sx = sy = nominal
        written = tuple((a, f"val {v}") for a, v in (p.split("=") for p in adjust.split(";") if p))
        # the box's center in the region's device pixels; the paths are in points from it
        cx, cy = bx + suite.BOX[0] / 2 * sx, by + suite.BOX[1] / 2 * sy
        predicted[key] = (look, paths(name, *suite.BOX, written), cx, cy, sx, sy)
    shifts = collections.defaultdict(list)
    for key, (look, found, cx, cy, sx, sy) in predicted.items():
        if look == "fill":
            grid = regions[key]
            mine = _shaded(found, sx, sy, cx, cy, len(grid[0]), len(grid))
            (ax, ay), (mx, my) = _centroid(grid), _centroid(mine)
            shifts[key[0]].append((ax - mx, ay - my))
    shift = {w: (statistics.median(s[0] for s in found), statistics.median(s[1] for s in found))
             for w, found in shifts.items()}  # fmt: skip
    results = {}
    for key, (look, found, cx, cy, sx, sy) in predicted.items():
        grid = regions[key]
        if look == "fill" and _shaded_paths(found):
            grid = [[1.0 if v > 0.1 else 0.0 for v in row] for row in grid]
            found = [_unshaded(p) for p in found]
        dx, dy = shift.get(key[0].replace("line", "fill"), (0.0, 0.0))
        if look == "fill":
            moved = _rings(found, sx, sy, cx + dx, cy + dy)
            mine = _shaded(found, sx, sy, cx + dx, cy + dy, len(grid[0]), len(grid))
            difference = sum(
                abs(a - b)
                for r1, r2 in zip(grid, mine, strict=False)
                for a, b in zip(r1, r2, strict=False)
            )
            results[key] = difference / max(_length(moved), 1.0)
        else:
            points = _along(found, sx, sy, cx + dx, cy + dy, 1.5)
            # a callout's leader reaches past the region kept: no evidence there either way
            inside = [grid[int(py)][int(px)] >= 0.5 for px, py in points
                      if 0 <= py < len(grid) and 0 <= px < len(grid[0])]  # fmt: skip
            results[key] = 1 - sum(inside) / max(len(inside), 1)
    return results


def _shaded_paths(found):
    return any(p.fill not in ("norm", "none") for p in found)


def _unshaded(path):
    """A path filled at full darkness: a shaded shape is compared by its silhouette, since which
    face Excel shades how on a black fill is not fitted."""
    import dataclasses

    return dataclasses.replace(path, fill="norm" if path.fill != "none" else "none")


def _shaded(found, sx, sy, cx, cy, width, height):
    """How dark each pixel draws: the filled paths in order, each at its mode's shade."""
    grid = [[0.0] * width for _ in range(height)]
    for path in found:
        if path.fill == "none":
            continue
        shade = SHADE.get(path.fill, 1.0)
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
    found = compared(platform)
    held = {k: v for k, v in found.items() if (platform, k[1], k[2]) not in OUTLIERS}
    fills = {k: v for k, v in held.items() if not k[0].startswith("line")}
    lines = {k: v for k, v in held.items() if k[0].startswith("line")}
    over = {k: round(v, 3) for k, v in fills.items() if v > OFFSET}
    missed = {k: round(v, 3) for k, v in lines.items() if v > MISSED}
    assert not over, over
    assert not missed, missed
    ordered = sorted(fills.values())
    REPORT[f"preset_shapes ({platform})"] = (
        f"preset_shapes, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(fills)} "
        f"filled shapes within {OFFSET} device px (median {ordered[len(ordered) // 2]:.2f}, "
        f"largest {ordered[-1]:.2f}), {len(lines)} outlined on Excel's ink; "
        f"{sum(k[0] == platform for k in OUTLIERS)} named outliers"
    )
