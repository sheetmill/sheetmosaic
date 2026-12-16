"""The capture suite ``shape_core`` (how Excel draws a shape's geometry, fill, outline, arrowheads
and shadow, §4.22), without Excel.

The workbook is built and laid out with sheetmosaic. Each case's region is drawn in device
pixels as a screen draws it (``tests/shape_raster.py``: the gridlines, then every shape near the
region, its shadow, fill and outline), and measured as the capture measures Excel's window: for
each role color, the box and area of the pixels that blend the paper with it at least a third
of the way. Both are compared with ``tests/captures/shape_core.tsv`` (Excel for Mac) and
``tests/captures/windows/shape_core.tsv`` (Excel for Windows).
"""

import csv
import statistics

import pytest
from capture import shape_core as suite

import sheetmosaic
from tests.capture_report import REPORT
from tests.shape_raster import Canvas

pytest.importorskip("openpyxl")
pytest.importorskip("capture.sparklines")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "shape_core.tsv",
}
SCALE = {"mac": 2.0, "windows": 4 / 3}
"""Device pixels a point at zoom 100: the Mac's display is 2x, Windows' 96 dpi."""
GRID = {"mac": ("D4D4D4", 2, 1, 0), "windows": ("E0E0E0", 1, 0, 0)}
"""The gridlines' color, width in device pixels and pixels before a column's and a row's edge,
as the captures' pictures show them: a row's top is the first pixel row of the gridline above
it (xlformat's CAPTURING item 159), the Mac's two pixel columns straddle a column's edge as the
captures measure it: a light shadow over a gridline reads as shadow, so they are drawn under the
objects."""
EDGE = {"mac": 0.97, "windows": 0.84}
"""The largest distance of a role's box edge from Excel's, in points. On the Mac the median is
0.05 and 90% are within 0.47 (a device pixel); the largest, 0.92, are the ends of the diagonal
lines. On Windows the median is 0.03 and 90% are within 0.08; the largest, 0.83, is
the ellipse's fill, a device pixel short at its right."""
AREA = 0.07
"""The largest share by which a role's area differs from Excel's. The median is 0.1% on both
platforms; 90% are within 4% on the Mac and 7.6% on Windows, where a line with an end draws
about a sixth of a device pixel wider along its whole length (the arrowhead cases, 6.2% to
6.9%; no rule yet)."""
OUTLIERS = {
    ("windows", "arrow med", "line"): (1.54, AREA),
    ("windows", "ellipse", "line"): (EDGE["windows"], 0.11),
    ("windows", "rect turned 30", "line"): (EDGE["windows"], 0.31),
    ("windows", "line turned 45", "line"): (EDGE["windows"], 0.12),
    ("mac", "rect turned 30", "line"): (EDGE["mac"], 0.11),
}
"""Cases beyond the tolerances, each with its own bounds (edge, area) and its reason:

- Windows' open arrow: its lower arm reaches 1.53 pt (two device pixels) lower than the layout's
  mitered strokes, the Mac's within its tolerance (no rule yet).
- Thin outlines that are not straight along the pixels: Excel anti-aliases a curved or turned
  line of one or two device pixels over more pixels than the measure's sampling of the layout
  does (Windows' ellipse 10.3% less, its turned rectangle's one-pixel outline 30.6% less, its
  turned 2 pt line 11.6% more; the Mac's turned rectangle 10.3% less); their boxes agree.
"""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("shape_core")
    suite.build(folder)
    return folder / "shape_core.xlsx"


def captured(platform):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


def shown(rendered, region, platform):
    """Each role's box (left, top, right, bottom) and area in ``region``, in points."""
    from capture.sparklines import _role

    scale = SCALE[platform]
    first, last = (sheetmosaic.CellRange.parse(c) for c in region.split(":"))
    columns = {c.index: c for c in rendered.columns}
    rows = {r.index: r for r in rendered.rows}
    left, top = columns[first.min_col].x_pt, rows[first.min_row].y_pt
    right = columns[last.min_col].x_pt + columns[last.min_col].width_pt
    bottom = rows[last.min_row].y_pt + rows[last.min_row].height_pt
    x0, y0 = round(left * scale), round(top * scale)
    canvas = Canvas(x0, y0, round(right * scale) - x0, round(bottom * scale) - y0, scale)
    canvas.grid([c.x_pt for c in rendered.columns], [r.y_pt for r in rendered.rows],
                *GRID[platform])  # fmt: skip
    for draw in rendered.shapes:  # every shape that may reach the region, a turned one too
        reach = max(draw.width, draw.height) / 2 + 12
        cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
        if cx - reach < right and cx + reach > left and cy - reach < bottom and cy + reach > top:
            canvas.draw(draw)
    rgb = {role: tuple(int(c[k : k + 2], 16) for k in (0, 2, 4)) for role, c in suite.ROLES.items()}
    found: dict[str, list[tuple[int, int]]] = {role: [] for role in rgb}
    roles: dict[tuple[int, ...], str | None] = {}  # most pixels repeat: paper, grid, a fill
    for j, line in enumerate(canvas.pixels):
        for i, pixel in enumerate(line):
            key = tuple(map(round, pixel))
            role = roles[key] if key in roles else roles.setdefault(key, _role(key, rgb))
            if role is not None:
                found[role].append((i, j))
    out = {}
    for role, pixels in found.items():
        if pixels:
            xs, ys = [p[0] for p in pixels], [p[1] for p in pixels]
            box = (left + min(xs) / scale, top + min(ys) / scale,
                   left + (max(xs) + 1) / scale, top + (max(ys) + 1) / scale)  # fmt: skip
            out[role] = (box, len(pixels) / scale**2)
    return out


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_shape_draws_where_excel_draws_it(built, platform):
    rendered = sheetmosaic.read(built, platform=platform, ref="A1:AK50").layout("excel")
    edges, areas, outliers = [], [], 0
    for row in captured(platform):
        got = shown(rendered, row["region"], platform)
        for role in suite.ROLES:
            key = (platform, row["case"], role)
            if not row[f"{role}_box"]:
                assert role not in got, key
                continue
            assert role in got, key
            box, area = got[role]
            want = [float(v) for v in row[f"{role}_box"].split(",")]
            near = [abs(a - b) for a, b in zip(box, want, strict=True)]
            share = abs(area - float(row[f"{role}_area"])) / float(row[f"{role}_area"])
            edge, most = OUTLIERS.get(key, (EDGE[platform], AREA))
            outliers += key in OUTLIERS
            assert max(near) <= edge, (key, near)
            assert share <= most, (key, share)
            edges += near
            areas.append(share)
    REPORT[f"shape_core ({platform})"] = (
        f"shape_core, Excel for {'Mac' if platform == 'mac' else 'Windows'}: "
        f"{len(areas)} roles drawn as Excel draws them, their edges within {max(edges):.2f} pt "
        f"(median {statistics.median(edges):.2f}), areas within {max(areas):.1%} "
        f"(median {statistics.median(areas):.1%}); {outliers} named outliers"
    )


def test_each_case_is_drawn(built):
    sheet = sheetmosaic.read(built, platform="mac")
    assert len(sheet.shapes) == len(suite.CASES)
    assert all(s._drawn for s in sheet.shapes)
    assert not [n.code for n in sheet.notices if n.code.startswith("drawing.")]
