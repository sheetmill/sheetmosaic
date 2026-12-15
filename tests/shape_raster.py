"""Draw shapes as a screen draws them, in device pixels, for the shape suites' tests.

Each ``ShapeDraw`` is drawn as an output draws it (its path flipped and turned about its box's
center, the fill inside, the outline along it with its dashes, joins and ends, the shadow under
it, moved and blurred), over white paper, on a grid of device pixels. The outline is snapped as
a screen snaps it: a line of an odd number of device pixels centered on a pixel's middle, one of
an even number on a pixel's edge; a fill's corners on pixel edges. Coverage is exact across each
pixel row's sub-rows (``ROWS`` of them), so anti-aliased edges blend as a screen blends them.
Standard library only.
"""

from __future__ import annotations

import math
from collections.abc import Iterable
from itertools import pairwise

from sheetmosaic._shape_draw import ends
from sheetmosaic._shape_model import GradientDraw, LineDraw, Paint, ShapeDraw

ROWS = 5
"""Sub-rows a pixel row is sampled in."""
CURVE_STEPS = 24
CIRCLE_STEPS = 16

Point = tuple[float, float]
Polygon = list[Point]


class Canvas:
    """RGB pixels over white paper, ``scale`` pixels a point.

    ``width`` by ``height`` pixels from pixel (``left``, ``top``).
    """

    def __init__(self, left: int, top: int, width: int, height: int, scale: float) -> None:
        self.left, self.top = left, top
        self.width, self.height, self.scale = width, height, scale
        self.pixels = [[(255.0, 255.0, 255.0)] * width for _ in range(height)]

    def paint(self, coverage: dict[tuple[int, int], float], color: str, alpha: float) -> None:
        rgb = [int(color[k : k + 2], 16) for k in (0, 2, 4)]
        for (x, y), share in coverage.items():
            x, y = x - self.left, y - self.top
            if 0 <= x < self.width and 0 <= y < self.height and share > 0:
                a = min(share, 1.0) * alpha
                old = self.pixels[y][x]
                self.pixels[y][x] = tuple(o + (c - o) * a for o, c in zip(old, rgb, strict=True))

    def grid(
        self,
        xs: Iterable[float],
        ys: Iterable[float],
        color: str,
        pixels: int,
        before: int = 0,
        before_rows: int | None = None,
    ) -> None:
        """Gridlines ``pixels`` wide from each edge at ``xs`` and ``ys`` (points).

        They lie under what is drawn after, ``before`` of their pixels before a column's edge and
        ``before_rows`` (``before`` where not given) before a row's.
        """
        rows_before = before if before_rows is None else before_rows
        rgb = tuple(float(int(color[k : k + 2], 16)) for k in (0, 2, 4))
        for x in xs:
            for i in range(round(x * self.scale) - before, round(x * self.scale) - before + pixels):
                for j in range(self.height):
                    if 0 <= i - self.left < self.width:
                        self.pixels[j][i - self.left] = rgb
        for y in ys:
            for j in range(round(y * self.scale) - rows_before,
                           round(y * self.scale) - rows_before + pixels):  # fmt: skip
                if 0 <= j - self.top < self.height:
                    self.pixels[j - self.top] = [rgb] * self.width

    def paint_each(self, coverage: dict[tuple[int, int], float], colored) -> None:
        """Paint ``coverage`` with each pixel's own color and opacity, ``colored(x, y)``."""
        for (x, y), share in coverage.items():
            if share <= 0:
                continue
            found = colored(x + 0.5, y + 0.5)
            if found is None:
                continue
            paint, extra = found
            self.paint({(x, y): share * extra}, paint.color, paint.alpha)

    def draw(self, draw: ShapeDraw) -> None:
        """One shape: shadow, glow, reflection, fill, inner shadow, then outline and ends."""
        fill, line = self._layers(draw)
        if draw.shadow is not None:
            shadow = draw.shadow
            moved = [
                [(x + shadow.dx * self.scale, y + shadow.dy * self.scale) for x, y in p]
                for p in fill + line
            ]
            covered = cover(moved)
            if shadow.blur > 0:
                covered = blur(covered, shadow.blur * self.scale)
            self.paint(covered, shadow.paint.color, shadow.paint.alpha)
        if draw.glow is not None:
            glow = draw.glow
            covered = blur(cover(fill + line), glow.blur * self.scale)
            boosted = {k: min(1.0, v * glow.gain) for k, v in covered.items()}
            self.paint(boosted, glow.paint.color, glow.paint.alpha)
        if draw.reflection is not None and draw._fill is not None:
            self._reflection(draw)
        covered_fill = cover(fill)
        if isinstance(draw._fill, Paint):
            self.paint(covered_fill, draw._fill.color, draw._fill.alpha)
        elif isinstance(draw._fill, GradientDraw):
            back = _unplacer(draw, self.scale)
            found = draw._fill
            self.paint_each(covered_fill, lambda x, y: (shade(found, *back(x, y)), 1.0))
        if draw.inner_shadow is not None and fill:
            self._inner(draw, fill, covered_fill)
        if draw._line is not None:
            self.paint(cover(line), draw._line.paint.color, draw._line.paint.alpha)

    def _reflection(self, draw: ShapeDraw) -> None:
        found = draw.reflection
        frame_h = _frame_size(draw)[1]
        place = _placer(draw, self.scale)
        top = frame_h / 2 + found.gap
        mirrored = [
            [place((x, frame_h + found.gap - y)) for x, y in run] for run in _runs(draw._path)
        ]
        covered = blur(cover(mirrored), found.blur * self.scale) if found.blur else cover(mirrored)
        back = _unplacer(draw, self.scale)

        def colored(x: float, y: float):
            fx, fy = back(x, y)
            share = (fy - top) / frame_h if frame_h else 1.0
            if share < 0 or share > found.end:
                return None
            ramp = found.start_alpha + (found.end_alpha - found.start_alpha) * share / found.end
            source = draw._fill
            if isinstance(source, GradientDraw):
                source = shade(source, fx, frame_h + found.gap - fy)
            return source, ramp

        self.paint_each(covered, colored)

    def _inner(self, draw: ShapeDraw, fill: list[Polygon], covered_fill) -> None:
        shadow = draw.inner_shadow
        dx, dy = -shadow.dx * self.scale, -shadow.dy * self.scale
        moved = cover([[(x + dx, y + dy) for x, y in polygon] for polygon in fill])
        pad = math.ceil(3 * shadow.blur * self.scale + abs(dx) + abs(dy)) + 2
        xs = [x for x, _ in covered_fill]
        ys = [y for _, y in covered_fill]
        outside = {
            (x, y): 1.0 - min(1.0, moved.get((x, y), 0.0))
            for y in range(min(ys) - pad, max(ys) + pad + 1)
            for x in range(min(xs) - pad, max(xs) + pad + 1)
        }
        if shadow.blur > 0:
            outside = blur(outside, shadow.blur * self.scale)
        kept = {k: v * min(1.0, outside.get(k, 0.0)) for k, v in covered_fill.items()}
        self.paint(kept, shadow.paint.color, shadow.paint.alpha)

    def _layers(self, draw: ShapeDraw) -> tuple[list[Polygon], list[Polygon]]:
        """The fill's and the outline's polygons in device pixels."""
        place = _placer(draw, self.scale)
        snap_fill = draw.rotation % 90 == 0
        fill: list[Polygon] = []
        if draw._fill is not None:
            for run in _runs(draw._path):
                points = [place(p) for p in run]
                fill.append([(round(x), round(y)) for x, y in points] if snap_fill else points)
        line: list[Polygon] = []
        if draw._line is not None:
            line = self._outline(draw, draw._line, place, snap_fill)
        return fill, line

    def _outline(self, draw: ShapeDraw, found: LineDraw, place, snap: bool) -> list[Polygon]:
        stroked, shapes = ends(draw._path, found)
        width = found.width * self.scale
        pixels = round(width)

        def snapped(p: Point) -> Point:
            x, y = place(p)
            if not snap:
                return x, y
            if pixels % 2:
                return math.floor(x) + 0.5, math.floor(y) + 0.5
            return round(x), round(y)

        polygons: list[Polygon] = []
        for run, closed in _runs_closed(stroked):
            points = [snapped(p) for p in run]
            for piece in _dashed(points, closed, [d * self.scale for d in found.dash]):
                polygons += _stroke(piece, width / 2, found.join, found.cap)
        for kind, values in shapes:
            if kind == "ellipse":
                x, y, rx, ry, angle = values
                turn = math.radians(angle)
                ring = [
                    (
                        x + rx * math.cos(t) * math.cos(turn) - ry * math.sin(t) * math.sin(turn),
                        y + rx * math.cos(t) * math.sin(turn) + ry * math.sin(t) * math.cos(turn),
                    )
                    for t in (2 * math.pi * k / 32 for k in range(32))
                ]
                polygons.append([place(p) for p in ring])
                continue
            points = [place((values[k], values[k + 1])) for k in range(0, len(values), 2)]
            if kind == "polygon":
                polygons.append(points)
            else:
                polygons += _stroke(points, width / 2, "miter", "flat")
        return polygons


def _placer(draw: ShapeDraw, scale: float):
    cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
    turn = math.radians(draw.rotation)
    cos, sin = math.cos(turn), math.sin(turn)

    def place(p: Iterable[float]) -> Point:
        x, y = p
        x, y = (-x if draw.flip_h else x), (-y if draw.flip_v else y)
        return (cx + x * cos - y * sin) * scale, (cy + x * sin + y * cos) * scale

    return place


def _frame_size(draw: ShapeDraw) -> tuple[float, float]:
    rotation = draw.rotation % 360
    swapped = 45 <= rotation < 135 or 225 <= rotation < 315
    return (draw.height, draw.width) if swapped else (draw.width, draw.height)


def _unplacer(draw: ShapeDraw, scale: float):
    """Device pixels back to the path's frame (``_placer`` undone)."""
    cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
    turn = math.radians(draw.rotation)
    cos, sin = math.cos(turn), math.sin(turn)

    def back(px: float, py: float) -> Point:
        x, y = px / scale - cx, py / scale - cy
        x, y = x * cos + y * sin, -x * sin + y * cos
        return (-x if draw.flip_h else x), (-y if draw.flip_v else y)

    return back


def shade(found: GradientDraw, x: float, y: float) -> Paint:
    """A gradient's color at (``x``, ``y``) in the path's frame."""
    if found.kind == "linear":
        vx, vy = found.x2 - found.x1, found.y2 - found.y1
        size = vx * vx + vy * vy
        at = ((x - found.x1) * vx + (y - found.y1) * vy) / size if size else 0.0
    elif found.kind == "circle":
        radius = math.hypot(found.x2 - found.x1, found.y2 - found.y1)
        at = math.hypot(x - found.x1, y - found.y1) / radius if radius else 0.0
    else:
        hx, hy = abs(found.x2 - found.x1), abs(found.y2 - found.y1)
        at = max(abs(x - found.x1) / hx if hx else 0.0, abs(y - found.y1) / hy if hy else 0.0)
    stops = found.stops
    if at <= stops[0].offset:
        return stops[0].paint
    for before, after in pairwise(stops):
        if at <= after.offset:
            span = after.offset - before.offset
            share = (at - before.offset) / span if span else 1.0
            a = [int(before.paint.color[k : k + 2], 16) for k in (0, 2, 4)]
            b = [int(after.paint.color[k : k + 2], 16) for k in (0, 2, 4)]
            mixed = "".join(f"{round(p + (q - p) * share):02X}" for p, q in zip(a, b, strict=True))
            return Paint(
                mixed, before.paint.alpha + (after.paint.alpha - before.paint.alpha) * share
            )
    return stops[-1].paint


def _runs(path) -> list[list[Point]]:
    return [run for run, _ in _runs_closed(path)]


def _runs_closed(path) -> list[tuple[list[Point], bool]]:
    """The path's subpaths, cubics flattened, each with whether it is closed."""
    runs: list[tuple[list[Point], bool]] = []
    current: list[Point] = []
    for command, values in path:
        if command == "move":
            if current:
                runs.append((current, False))
            current = [(values[0], values[1])]
        elif command == "line":
            current.append((values[0], values[1]))
        elif command == "cubic":
            (x0, y0), (x1, y1, x2, y2, x3, y3) = current[-1], values
            for k in range(1, CURVE_STEPS + 1):
                t = k / CURVE_STEPS
                u = 1 - t
                current.append((
                    u**3 * x0 + 3 * u * u * t * x1 + 3 * u * t * t * x2 + t**3 * x3,
                    u**3 * y0 + 3 * u * u * t * y1 + 3 * u * t * t * y2 + t**3 * y3,
                ))  # fmt: skip
        elif command == "close" and current:
            if current[-1] != current[0]:
                current.append(current[0])
            runs.append((current, True))
            current = []
    if current:
        runs.append((current, False))
    return runs


def _dashed(points: list[Point], closed: bool, dash: list[float]) -> list[tuple[list[Point], bool]]:
    """The polyline cut into its dashes; each piece and whether it closes on itself."""
    if not dash:
        return [(points, closed)]
    pieces: list[tuple[list[Point], bool]] = []
    k, left, on = 0, dash[0], True
    current: list[Point] = [points[0]]
    for a, b in pairwise(points):
        length = math.dist(a, b)
        done = 0.0
        while length - done > left:
            done += left
            t = done / length
            p = (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)
            if on:
                current.append(p)
                pieces.append((current, False))
            current = [p]
            k = (k + 1) % len(dash)
            left, on = dash[k], not on
        left -= length - done
        if on:
            current.append(b)
        else:
            current = [b]
    if on and len(current) > 1:
        pieces.append((current, False))
    return pieces


def _stroke(piece, half: float, join: str, cap: str) -> list[Polygon]:
    """A polyline's stroke as polygons: a quadrilateral a segment, and its joins."""
    points, closed = piece if isinstance(piece, tuple) else (piece, False)
    polygons: list[Polygon] = []
    segments = [(a, b) for a, b in pairwise(points) if a != b]
    for (ax, ay), (bx, by) in segments:
        length = math.hypot(bx - ax, by - ay)
        nx, ny = -(by - ay) / length * half, (bx - ax) / length * half
        ex, ey = (bx - ax) / length * half, (by - ay) / length * half
        if cap == "flat":
            ex = ey = 0.0
        polygons.append([(ax + nx - ex, ay + ny - ey), (bx + nx + ex, by + ny + ey),
                         (bx - nx + ex, by - ny + ey), (ax - nx - ex, ay - ny - ey)])  # fmt: skip
    joints = list(pairwise(segments))
    if closed and len(segments) > 1:
        joints.append((segments[-1], segments[0]))
    for (a, b), (_, c) in joints:
        if join == "round":
            polygons.append([
                (b[0] + half * math.cos(t), b[1] + half * math.sin(t))
                for t in (2 * math.pi * k / CIRCLE_STEPS for k in range(CIRCLE_STEPS))
            ])  # fmt: skip
            continue
        d1, d2 = _unit(a, b), _unit(b, c)
        cross = d1[0] * d2[1] - d1[1] * d2[0]
        if abs(cross) < 1e-9:
            continue
        side = -1 if cross > 0 else 1  # the outer side
        p1 = (b[0] - d1[1] * half * side, b[1] + d1[0] * half * side)
        p2 = (b[0] - d2[1] * half * side, b[1] + d2[0] * half * side)
        wedge = [b, p1, p2]
        if join == "miter":
            t = ((p2[0] - p1[0]) * d2[1] - (p2[1] - p1[1]) * d2[0]) / cross
            wedge = [b, p1, (p1[0] + d1[0] * t, p1[1] + d1[1] * t), p2]
        polygons.append(wedge)
    return polygons


def _unit(a: Point, b: Point) -> Point:
    length = math.dist(a, b)
    return (b[0] - a[0]) / length, (b[1] - a[1]) / length


def _oriented(polygon: Polygon) -> Polygon:
    area = sum(
        x0 * y1 - x1 * y0
        for (x0, y0), (x1, y1) in zip(polygon, polygon[1:] + polygon[:1], strict=True)
    )
    return polygon if area >= 0 else polygon[::-1]


def cover(polygons: list[Polygon]) -> dict[tuple[int, int], float]:
    """Each pixel's share covered by the polygons' union (each one oriented alike, nonzero)."""
    edges = []
    for polygon in polygons:
        if len(polygon) < 3:
            continue
        ring = _oriented(polygon)
        for (x0, y0), (x1, y1) in zip(ring, ring[1:] + ring[:1], strict=True):
            if y0 != y1:
                edges.append((x0, y0, x1, y1, 1 if y1 > y0 else -1))
    if not edges:
        return {}
    top = math.floor(min(min(e[1], e[3]) for e in edges))
    bottom = math.ceil(max(max(e[1], e[3]) for e in edges))
    found: dict[tuple[int, int], float] = {}
    for row in range(top, bottom):
        for sub in range(ROWS):
            y = row + (sub + 0.5) / ROWS
            crossings = sorted(
                (x0 + (y - y0) * (x1 - x0) / (y1 - y0), w)
                for x0, y0, x1, y1, w in edges
                if min(y0, y1) <= y < max(y0, y1)
            )
            winding = 0
            for (x, w), (nxt, _) in pairwise(crossings):
                winding += w
                if winding and nxt > x:
                    _span(found, row, x, nxt)
    return found


def _span(found: dict[tuple[int, int], float], row: int, a: float, b: float) -> None:
    for column in range(math.floor(a), math.ceil(b)):
        share = min(b, column + 1) - max(a, column)
        if share > 0:
            found[(column, row)] = found.get((column, row), 0.0) + share / ROWS


def blur(found: dict[tuple[int, int], float], sigma: float) -> dict[tuple[int, int], float]:
    """A Gaussian blur of standard deviation ``sigma`` pixels: three box blurs each way."""
    if not found:
        return found
    pad = math.ceil(3 * sigma) + 2
    xs = [x for x, _ in found]
    ys = [y for _, y in found]
    x0, y0 = min(xs) - pad, min(ys) - pad
    w, h = max(xs) - x0 + pad + 1, max(ys) - y0 + pad + 1
    grid = [[0.0] * w for _ in range(h)]
    for (x, y), share in found.items():
        grid[y - y0][x - x0] = min(share, 1.0)
    # box widths for three passes approximating the Gaussian (W. Jarosz's construction)
    ideal = math.sqrt(12 * sigma * sigma / 3 + 1)
    low = int(ideal) - (int(ideal) % 2 == 0)
    count = round((12 * sigma * sigma - 3 * low * low - 12 * low - 9) / (-4 * low - 4))
    boxes = [low if k < count else low + 2 for k in range(3)]
    for size in boxes:
        grid = [_box(row, size) for row in grid]
        columns = [_box([grid[j][i] for j in range(h)], size) for i in range(w)]
        grid = [[columns[i][j] for i in range(w)] for j in range(h)]
    return {(x0 + i, y0 + j): v for j, row in enumerate(grid) for i, v in enumerate(row) if v}


def _box(values: list[float], size: int) -> list[float]:
    half = size // 2
    total = sum(values[:half])
    out = []
    n = len(values)
    for i in range(n):
        if i + half < n:
            total += values[i + half]
        if i - half - 1 >= 0:
            total -= values[i - half - 1]
        out.append(total / size)
    return out
