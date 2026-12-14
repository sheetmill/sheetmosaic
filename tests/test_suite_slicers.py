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
