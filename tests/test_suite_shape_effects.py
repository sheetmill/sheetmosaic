"""The capture suite ``shape_effects`` (gradient fills, glow, inner shadows and reflections as
Excel draws them, §4.22), without Excel.

The workbooks are built and laid out with sheetmosaic; each case's region is drawn in device
pixels as a screen draws it (``tests/shape_raster.py``) and sampled where the capture sampled
Excel's window: three lines of colors at 1 point steps (``tests/captures/shape_effects.tsv.gz``
for Excel for Mac, ``tests/captures/windows/shape_effects.tsv.gz`` for Excel for Windows). The
metric is the one fixed before the effects were first captured: over the samples either side
shows as more than 4 levels from white, leaving out those within a device pixel of the shape's
box (Excel for Windows draws a shape's edge without anti-aliasing, a screen does not), the mean
absolute error at most 4 levels of 255 and at most 2% of the samples off by more than 32 levels
in a channel.
"""

import csv
import gzip
import statistics

import pytest
from capture import shape_effects as suite

import sheetmosaic
from tests.capture_report import REPORT
from tests.shape_raster import Canvas
from tests.test_suite_shape_core import GRID, SCALE

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "shape_effects.tsv.gz",
}
MAE, BAD, OFF, WHITE = 4.0, 0.02, 32, 4
EDGE = 0.15
"""How near a pixel's edge, in device pixels, a sample's place is uncertain by a pixel."""
REPORTED = {"soft 5", "soft 15", "focus top left", "focus low left", "focus right"}
"""Cases the layout draws without the effect or approximately, each reported (``shape.effect``,
``shape.gradient``): measured and listed, not held to the metric."""
OUTLIERS: dict[tuple[str, str], tuple[float, float]] = {}
"""Cases past the metric, with their own bounds (mean error, share off) and reasons."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("shape_effects")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


def captured(platform):
    with gzip.open(CAPTURES[platform], "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


def _rgb(text):
    return tuple(int(text[k : k + 2], 16) for k in (0, 2, 4))


def compared(rendered, platform, records):
    """Each case's (mean error, share off, samples) over its three profiles."""
    scale = SCALE[platform]
    columns = {c.index: c for c in rendered.columns}
    rows = {r.index: r for r in rendered.rows}
    shapes = {d.shape.name.rsplit(" ", 1)[0]: d for d in rendered.shapes}
    found = {}
    for case in dict.fromkeys(r["case"] for r in records):
        lines = [r for r in records if r["case"] == case]
        first, last = (sheetmosaic.CellRange.parse(c) for c in lines[0]["region"].split(":"))
        left, top = columns[first.min_col].x_pt, rows[first.min_row].y_pt
        right = columns[last.min_col].x_pt + columns[last.min_col].width_pt
        bottom = rows[last.min_row].y_pt + rows[last.min_row].height_pt
        x0, y0 = round(left * scale), round(top * scale)
        canvas = Canvas(x0, y0, round(right * scale) - x0, round(bottom * scale) - y0, scale)
        canvas.grid([c.x_pt for c in rendered.columns], [r.y_pt for r in rendered.rows],
                    *GRID[platform])  # fmt: skip
        draw = shapes[case]
        canvas.draw(draw)
        box = (draw.left, draw.top, draw.left + draw.width, draw.top + draw.height)
        band = 1 / scale
        errors, off = [], 0
        for line in lines:
            colors = line["colors"].split(",")
            across = line["profile"] in ("h", "q")
            sx, sy = (float(v) for v in line["start"].split(","))
            for n, color in enumerate(colors):
                x = sx + (n + 0.5 if across else 0.0)
                y = sy + (0.0 if across else n + 0.5)
                if any(abs(x - e) <= band for e in (box[0], box[2])) and box[1] <= y <= box[3]:
                    continue
                if any(abs(y - e) <= band for e in (box[1], box[3])) and box[0] <= x <= box[2]:
                    continue
                # Every line runs along a gridline (the regions' rows and columns are whole):
                # a sample within ``EDGE`` of a pixel's edge falls on either side of it in the
                # capture, as the scale measured on screen lies a hair over or under the
                # nominal one. There both pixels are candidates, and the nearer counts.
                fx, fy = (x - left) * scale, (y - top) * scale
                xs = {round(fx), round(fx) - 1} if abs(fx - round(fx)) < EDGE else {int(fx)}
                ys = {round(fy), round(fy) - 1} if abs(fy - round(fy)) < EDGE else {int(fy)}
                want = _rgb(color)
                options = [
                    tuple(round(v) for v in canvas.pixels[j][i])
                    for i in xs
                    for j in ys
                    if 0 <= i < canvas.width and 0 <= j < canvas.height
                ]
                if not options:
                    continue
                got = min(
                    options, key=lambda o: sum(abs(a - b) for a, b in zip(o, want, strict=True))
                )
                if max(255 - c for c in (*want, *got)) <= WHITE:
                    continue
                diffs = [abs(a - b) for a, b in zip(want, got, strict=True)]
                errors.append(sum(diffs) / 3)
                off += max(diffs) > OFF
        found[case] = (statistics.fmean(errors) if errors else 0.0, off / max(len(errors), 1),
                       len(errors))  # fmt: skip
    return found


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_effect_draws_as_excel_draws_it(built, platform):
    records = captured(platform)
    results = {}
    for window in suite.WINDOWS:
        rendered = sheetmosaic.read(built[window], platform=platform, ref="A1:AJ50").layout("excel")
        mine = [r for r in records if r["window"] == window]
        results |= compared(rendered, platform, mine)
    held = {c: v for c, v in results.items() if c not in REPORTED}
    for case, (mae, bad, count) in held.items():
        most_mae, most_bad = OUTLIERS.get((platform, case), (MAE, BAD))
        assert count > 50, (platform, case, count)
        assert mae <= most_mae, (platform, case, round(mae, 2))
        assert bad <= most_bad, (platform, case, round(bad, 4))
    worst = max(held.values(), key=lambda v: v[0])
    REPORT[f"shape_effects ({platform})"] = (
        f"shape_effects, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(held)} "
        f"cases drawn as Excel draws them, mean error at most {worst[0]:.2f} levels (median "
        f"{statistics.median(v[0] for v in held.values()):.2f}), at most "
        f"{max(v[1] for v in held.values()):.1%} of samples off by more than {OFF}; "
        f"{len(REPORTED)} reported cases measured"
    )
