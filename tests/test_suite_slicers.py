"""The capture suites ``slicers`` and ``timelines`` (how Excel draws them), without Excel.

What the captures hold, before the layout draws either: a slicer's lines and fills at fixed
points down a column clear of its text (its box, its header's line, each button's border and
fill) are the same colors on both platforms, and the four states its cache stores draw four
different buttons; a timeline draws the selection its cache stores.
"""

import collections
import csv
import gzip

import pytest

pytest.importorskip("openpyxl")

from capture import slicers as suite
from capture import timelines

from tests.capture_report import REPORT

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "slicers.tsv.gz",
}
TIMELINES = {
    "mac": timelines.OUTPUT,
    "windows": timelines.ROOT / "tests" / "captures" / "windows" / "timelines.tsv.gz",
}
LINE = 1.0
"""Points a run of one color down a slicer may span to be a line (its box's, its header's, a
button's border): a run past it is a fill."""
FLAT = 40
"""The most colors down a slicer whose style fills without gradients; a gradient style
(SlicerStyleOther2) shades its buttons a device pixel at a time, which runs cannot follow."""


def regions(path, key):
    if not path.exists():
        pytest.skip(f"no capture {path.name} yet")
    found = collections.defaultdict(list)
    corner = {}
    with gzip.open(path, "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        for row in csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE):
            if not row.get("rgb"):  # a window Excel refused: one row and no picture
                continue
            name = (row["window"], row[key])
            pixels = []
            for run in row["rgb"].split(","):
                value, _, count = run.partition("*")
                pixels.extend([value] * int(count or 1))
            found[name].append(pixels)
            corner[name] = tuple(float(row[c]) for c in ("box_x", "box_y", "scale_x"))
    return found, corner


def columns(platform):
    """Each one-column slicer of a flat style: its lines and its buttons' fills down its box, as
    runs of one color 136 pt in from its left, clear of its text."""
    found, corner = regions(CAPTURES[platform], "slicer")
    out = {}
    for name, grid in found.items():
        window, slicer = name
        if suite.WINDOWS[window][int(slicer[1:]) - 1][1] != 1:
            continue
        bx, by, scale = corner[name]
        inside = grid[round(by) + 2 : round(by + suite.BOX[1] * scale) - 2]  # within its line
        column = [row[round(bx + 136 * scale)] for row in inside]
        if len(set(column)) > FLAT:
            continue
        runs, start = [], 0
        for k in range(1, len(column) + 1):
            if k == len(column) or column[k] != column[start]:
                runs.append((column[start], (k - start) / scale))
                start = k
        lines = [color for color, length in runs if length <= LINE]
        fills = [color for color, length in runs if 10 < length < 30][1:]  # the header's first
        out[name] = (lines, fills)
    return out


@pytest.mark.excel
def test_slicers_draw_the_same_lines_and_fills_on_both_platforms():
    mac, windows = columns("mac"), columns("windows")
    assert mac.keys() == windows.keys()
    assert len(mac) == sum(columns == 1 for window in suite.WINDOWS.values()
                           for _, columns in window) - 1  # one gradient style  # fmt: skip
    differ = {name: (mac[name], found) for name, found in windows.items() if mac[name] != found}
    assert not differ, differ


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_slicers_four_states_draw_four_buttons(platform):
    for name, (lines, fills) in columns(platform).items():
        # each button: its top border, its fill, its bottom border, where the style has them
        assert len(fills) == len(suite.STATES), (name, fills)
        borders = lines[1::2] if len(lines) > len(fills) else [None] * len(fills)
        looks = set(zip(fills, borders, strict=False))
        assert len(looks) == len(suite.STATES), (name, lines, fills)


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(TIMELINES))
def test_a_timeline_draws_the_selection_its_cache_stores(platform):
    found, corner = regions(TIMELINES[platform], "timeline")
    for name, grid in found.items():
        bx, by, scale = corner[name]
        # the period strip's middle, 72 pt down the 108 pt box at months: one row of tiles
        _, level = timelines.WINDOWS[name[0]][int(name[1][1:]) - 1]
        if level != 2:
            continue
        row = grid[round(by + 72 * scale)]
        colors = collections.Counter(row[round(bx) : round(bx + timelines.BOX[0] * scale)])
        # four months chosen of the eight in view: the chosen color covers about half the strip
        chosen = [c for c, n in colors.most_common(3) if n > 0.25 * len(row)]
        assert chosen, (name, colors.most_common(4))


TOLERANCE = 8
"""Per channel between the layout's color and Excel's: the captures' colors are exact (sRGB
displays), a gradient sampled a fraction of a pixel apart moves a few levels."""


def _inside(path, x, y):
    """Whether (x, y) lies inside a closed path (nonzero winding; curves as 12 chords)."""
    points, start, winding = [], None, 0
    for command, values in path:
        if command == "move":
            start = (values[0], values[1])
            points.append([start])
        elif command == "line":
            points[-1].append((values[0], values[1]))
        elif command == "cubic":
            x0, y0 = points[-1][-1]
            for i in range(1, 13):
                t, s = i / 12, 1 - i / 12
                points[-1].append((
                    s**3 * x0 + 3 * s * s * t * values[0] + 3 * s * t * t * values[2]
                    + t**3 * values[4],
                    s**3 * y0 + 3 * s * s * t * values[1] + 3 * s * t * t * values[3]
                    + t**3 * values[5],
                ))  # fmt: skip
    for ring in points:
        for (x0, y0), (x1, y1) in zip(ring, ring[1:] + ring[:1], strict=True):
            if (y0 <= y < y1 or y1 <= y < y0) and x < x0 + (y - y0) * (x1 - x0) / (y1 - y0):
                winding += 1 if y1 > y0 else -1
    return winding != 0


def _painted(draw, x, y):
    """The color the layout paints at (x, y), points from the box's corner: the topmost part."""
    from sheetmosaic._shape_model import Paint
    from tests.shape_raster import shade

    for part in reversed(draw.parts):
        if _inside(part.path, x, y):
            fill = part.fill
            return fill.color if isinstance(fill, Paint) else shade(fill, x, y).color
    return "FFFFFF"


def _samples(draw, platform):
    """Points to compare at, by name, in points from the box's corner: the middle of the header
    line and of each button's top border and face, a few points in from its right end."""
    from sheetmosaic._slicer_draw import GEOMETRY, PITCH

    geometry = GEOMETRY[platform]
    slicer = draw.slicer
    columns = slicer.columns
    x0, margin, first, extra, gap = (geometry.left, geometry.margin, geometry.first,
                                     geometry.extra, geometry.gap)  # fmt: skip
    span = (draw.width - x0 - margin - gap * (columns - 1)) / columns
    button = slicer.button_height + extra
    found = {"header line": (draw.width / 2, geometry.header_line + geometry.line / 2)}
    for k in range(len(slicer.items)):
        x = x0 + (k % columns) * (span + gap) + span - 4
        y = first + (k // columns) * (slicer.button_height + PITCH)
        found[f"button {k + 1}"] = (x, y + button / 2)
        found[f"button {k + 1} top"] = (x, y + 1.5)
        found[f"button {k + 1} bottom"] = (x, y + button - 1.5)
        if _painted(draw, x, y + geometry.border / 2) != _painted(draw, x, y + button / 2):
            found[f"button {k + 1} border"] = (x, y + geometry.border / 2)
    return found


@pytest.fixture(scope="module")
def drawn(tmp_path_factory):
    """Each slicer as the layout draws it, by platform and (window, slicer)."""
    import sheetmosaic

    folder = tmp_path_factory.mktemp("slicers")
    out = {}
    for platform in CAPTURES:
        for window, path in zip(suite.WINDOWS, suite.build(folder), strict=True):
            rendered = sheetmosaic.read(path, sheet="Sheet", platform=platform).layout("excel")
            for draw in rendered.slicers:
                out[(platform, window, draw.slicer.name)] = draw
    return out


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_every_slicer_is_drawn_as_excel_draws_it(platform, drawn):
    found, corner = regions(CAPTURES[platform], "slicer")
    differ, count = {}, 0
    for (window, slicer), grid in found.items():
        draw = drawn[(platform, window, slicer)]
        bx, by, scale = corner[(window, slicer)]
        for part, (x, y) in _samples(draw, platform).items():
            mine = _painted(draw, x, y)
            px, py = round(bx + x * scale), round(by + y * scale)
            theirs = [grid[py + d][px] for d in (-1, 0, 1)]
            count += 1
            if not any(_close(mine, t) for t in theirs):
                differ[(window, slicer, part)] = (mine, theirs[1])
    assert not differ, differ
    REPORT[f"slicers ({platform})"] = (
        f"slicers, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(found)} slicers, "
        f"{count} points of their lines and buttons drawn in Excel's colors, within a device pixel"
    )


def _close(a, b):
    return all(abs(int(a[k : k + 2], 16) - int(b[k : k + 2], 16)) <= TOLERANCE for k in (0, 2, 4))


@pytest.fixture(scope="module")
def drawn_timelines(tmp_path_factory):
    """Each timeline as the layout draws it, by platform and (window, timeline)."""
    import sheetmosaic

    folder = tmp_path_factory.mktemp("timelines")
    out = {}
    for platform in TIMELINES:
        for window, path in zip(timelines.WINDOWS, timelines.build(folder), strict=True):
            rendered = sheetmosaic.read(path, sheet="Sheet", platform=platform).layout("excel")
            for draw in rendered.timelines:
                out[(platform, window, draw.timeline.name)] = draw
    return out


def _timeline_samples(draw, platform):
    """Points to compare at: the frame's top line, the header's line, and the strip at months
    (a chosen month at its top, middle and bottom, and one not chosen) or, at another level,
    the middle of the selection as the layout places it."""
    from sheetmosaic._timeline_draw import GEOMETRY

    geometry = GEOMETRY[platform]
    top, bottom = geometry.strip
    middle = (top + bottom) / 2
    found = {
        "frame": (draw.width / 2, geometry.line / 2),
        "header line": (draw.width / 2, geometry.header_line + geometry.line / 2),
    }
    if draw.timeline.level == "months":
        found |= {"chosen top": (80.0, top + 1.0), "chosen": (80.0, middle),
                  "chosen bottom": (80.0, bottom - 1.0), "not chosen": (215.0, middle)}  # fmt: skip
    else:
        chosen = [p for p in draw.parts if p.fill is not None and not hasattr(p.fill, "color")]
        if chosen:
            xs = [v for c, vs in chosen[0].path if c != "close" for v in vs[0::2]]
            found["chosen"] = ((min(xs) + max(xs)) / 2, middle)
    return found


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(TIMELINES))
def test_every_timeline_is_drawn_as_excel_draws_it(platform, drawn_timelines):
    found, corner = regions(TIMELINES[platform], "timeline")
    differ, count = {}, 0
    for (window, name), grid in found.items():
        draw = drawn_timelines[(platform, window, name)]
        bx, by, scale = corner[(window, name)]
        for part, (x, y) in _timeline_samples(draw, platform).items():
            mine = _painted(draw, x, y)
            px, py = round(bx + x * scale), round(by + y * scale)
            theirs = [grid[py + d][px] for d in (-1, 0, 1)]
            count += 1
            if not any(_close(mine, t) for t in theirs):
                differ[(window, name, part)] = (mine, theirs[1])
    assert not differ, differ
    REPORT[f"timelines ({platform})"] = (
        f"timelines, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(found)} "
        f"timelines, {count} points of their frames, lines and period strips drawn in Excel's "
        "colors, within a device pixel"
    )
