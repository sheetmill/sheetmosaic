"""The capture suite ``controls`` (form controls as Excel draws them, §4.25), without Excel.

The workbooks are built and laid out with sheetmosaic; each case's region is drawn in device
pixels as a screen draws it (``tests/shape_raster.py``: the gridlines, then the drawing's objects
in z-order, a control's parts filled), without text, and compared with the region the capture
holds whole (``tests/captures/controls.tsv.gz`` for Excel for Mac,
``tests/captures/windows/controls.tsv.gz`` for Excel for Windows) by the colors controls are drawn
in (face, shadow, dark shadow): how many pixels of each, within ``SHARE`` of the capture's count
of them (and ``SLACK`` pixels), and where they lie, the box around them within ``EDGE`` device
pixels of the capture's. The look is matched by region colors, not pixels: text, which the
raster does not draw, is left out by the colors chosen.
"""

import collections
import csv
import gzip

import pytest

import sheetmosaic
from tests.capture_report import REPORT
from tests.shape_raster import Canvas, cover
from tests.test_suite_shape_core import GRID, SCALE

pytest.importorskip("openpyxl")
from capture import controls as suite

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "controls.tsv.gz",
}
COLORS = ("F0F0F0", "A0A0A0", "646464")
SHARE, SLACK, EDGE, FEW = 0.14, 8, 2, 20
"""Set from the errors' spread on both platforms: the counts' error at most 0.13 of the colors'
pixels in every case but the outliers, the box within two device pixels in all of them; a case
with fewer than ``FEW`` pixels of these colors (a Mac check box, a label) has no box to compare."""
_ACROSS = "a scroll bar across draws thinner than its box (20 of 24 pixels on Windows): not fitted"
OUTLIERS: dict[tuple[str, str, str], str] = {
    ("mac", "values", "scroll across"): _ACROSS,
    ("windows", "values", "scroll across"): _ACROSS,
    ("mac", "props", "scroll: VML 30, properties 80"): "its properties part's dx narrows the "
    "Mac's scroll bar: not fitted",
    **{
        ("windows", "kinds", name): "Excel draws the ring without antialiasing, the raster with"
        for name in ("radio unchecked", "radio checked", "radio checked large")
    },
    ("windows", "values", "radio flat"): "Excel draws the ring without antialiasing",
    **{
        (platform, "made", "list box and drop-down Excel made"): "Excel draws the drop-down it "
        "added flat (noThreeD), which the layout's drop-down does not follow yet"
        for platform in ("mac", "windows")
    },
    **{
        ("mac", window, name): "the Mac draws a list's track without its face where nothing "
        "scrolls, and its thumb and dotted track to another length on a tall or short list: "
        "not fitted (the track's place holds)"
        for window, name in (
            ("items", "Page 0"),
            ("items", "VML only, Page 0"),
            ("items", "Page 2, Max 3"),
            ("items", "6 rows high"),
            ("items", "2 rows high"),
            ("items_more", "suite's form, flat"),
            ("items_more", "6 rows high, Page 6, Max 0"),
            ("items_more", "6 rows high, Page 8, Max 0"),
            ("items_more", "VML Page 0, properties Page 4 and Max 1"),
        )
    },
    **{
        ("mac", "values", name): "the Mac's short scroll bar: its arrows and thumb lie up to 2 pt "
        "from the layout's (how it divides a short track is not fitted)"
        for name in ("scroll 30", "scroll 0", "scroll 100", "scroll 30, link 80")
    },
}
"""Cases past the metric, each with its reason: measured and listed, not held to it."""
HIGHLIGHT = {"mac": "AAD0B9", "windows": "0078D4"}
"""A list box's selected line, as each platform draws it (the Mac's from the capture's system)."""
LINE_SHARE, LINE_EDGE = 0.17, 4
"""Set from the selected lines' errors on both platforms: their pixels' count within 13% on
Windows and 16% on the Mac (the largest a list of 8 lines in 6 rows, and one of 4 lines in 2
rows whose glyphs cover much of each line), their box within 2 device pixels on Windows and 4
on the Mac (2 pt: its lines are whole points)."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("controls")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


def captured(platform):
    with gzip.open(CAPTURES[platform], "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        rows = list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))
    regions = collections.defaultdict(list)
    for row in rows:
        colors = []
        for run in row["colors"].split(","):
            color, _, count = run.partition("*")
            colors.extend([color] * int(count or 1))
        regions[(row["window"], row["case"])].append(colors)
    return regions


def _points(path):
    found = []
    for command, values in path:
        if command in ("move", "line"):
            found.append(values[:2])
        elif command == "cubic":
            x0, y0 = found[-1]
            for i in range(1, 9):
                t, s = i / 8, 1 - i / 8
                found.append((
                    s**3 * x0 + 3 * s * s * t * values[0] + 3 * s * t * t * values[2]
                    + t**3 * values[4],
                    s**3 * y0 + 3 * s * s * t * values[1] + 3 * s * t * t * values[3]
                    + t**3 * values[5],
                ))  # fmt: skip
    return found


def _box(grid, colors=COLORS):
    # a pixel of these colors beside another one: not a lone pixel of a glyph's antialiasing,
    # which on the Mac can be face-colored
    found = [(x, y) for y, row in enumerate(grid) for x, c in enumerate(row)
             if c in colors and ((x > 0 and row[x - 1] in colors) or (x + 1 < len(row)
                                 and row[x + 1] in colors))]  # fmt: skip
    if len(found) < FEW:
        return None
    xs, ys = [p[0] for p in found], [p[1] for p in found]
    return min(xs), min(ys), max(xs), max(ys)


_DRAWN = {}


def drawn(built, platform):
    """Each case's pixels as drawn here and as captured, as hex colors (drawn once a platform)."""
    key = (id(built), platform)
    if key not in _DRAWN:
        _DRAWN[key] = _draw(built, platform)
    return _DRAWN[key]


def _draw(built, platform):
    scale = SCALE[platform]
    regions = captured(platform)
    found = {}
    for window, path in built.items():
        sheet = sheetmosaic.read(path, platform=platform, ref="A1:AJ50")
        rendered = sheet.layout("excel")
        columns = {c.index: c for c in rendered.columns}
        rows = {r.index: r for r in rendered.rows}
        for k, case in enumerate(suite._of(window)):
            first = sheetmosaic.CellRange.parse(suite.region(k)[0])
            left, top = columns[first.min_col].x_pt, rows[first.min_row].y_pt
            theirs = regions[(window, case.name)]
            height, width = len(theirs), len(theirs[0])
            canvas = Canvas(round(left * scale), round(top * scale), width, height, scale)
            canvas.grid([c.x_pt for c in rendered.columns], [r.y_pt for r in rendered.rows],
                        *GRID[platform])  # fmt: skip
            control = sheet.controls[k]
            for item in rendered.objects:
                if getattr(item, "control", None) is control or (
                    window == "made" and hasattr(item, "control")
                ):  # the window made holds both of Excel's controls in its one region
                    for part in item.parts:
                        if part.fill is not None:
                            outline = [((item.left + x) * scale, (item.top + y) * scale)
                                       for x, y in _points(part.path)]  # fmt: skip
                            canvas.paint(cover([outline]), part.fill.color, part.fill.alpha)
                elif hasattr(item, "shape") and item.shape.name.startswith(case.name):
                    canvas.draw(item)

            hexed = "{:02X}".format
            mine = [["".join(map(hexed, map(round, p))) for p in row] for row in canvas.pixels]
            found[(window, case.name)] = (mine, theirs)
    return found


def compared(built, platform, colors=COLORS):
    """Each case's (count error, colors' pixels, box's largest edge error or ``None``)."""
    found = {}
    for key, (mine, theirs) in drawn(built, platform).items():
        counted = collections.Counter(c for row in mine for c in row)
        seen = collections.Counter(c for row in theirs for c in row)
        error = sum(abs(counted[c] - seen[c]) for c in colors)
        a, b = _box(mine, colors), _box(theirs, colors)
        edge = max(abs(p - q) for p, q in zip(a, b, strict=True)) if a and b else None
        if (a is None) != (b is None):
            edge = -1  # drawn by one of them only
        found[key] = (error, sum(seen[c] for c in colors), edge)
    return found


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_control_draws_as_excel_draws_it(built, platform):
    found = compared(built, platform)
    assert len(found) == len(suite.CASES)
    held = {k: v for k, v in found.items() if (platform, *k) not in OUTLIERS}
    for (window, case), (error, total, edge) in held.items():
        assert error <= max(SLACK, SHARE * total), (platform, window, case, error, total)
        assert edge is None or 0 <= edge <= EDGE, (platform, window, case, edge)
    shares = sorted(e / t for e, t, _ in held.values() if t >= 200)
    REPORT[f"controls ({platform})"] = (
        f"controls, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(held)} cases "
        f"drawn in Excel's colors, the counts' error at most {shares[-1]:.0%} (median "
        f"{shares[len(shares) // 2]:.0%}), boxes within {EDGE} device pixels; "
        f"{sum(k[0] == platform for k in OUTLIERS)} named outliers"
    )


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_list_box_draws_its_selected_lines_where_excel_draws_them(built, platform):
    lists = {k: v for k, v in compared(built, platform, (HIGHLIGHT[platform],)).items()
             if k[0] in ("items", "items_more", "made")}  # fmt: skip
    assert sum(total > 0 for _, total, _ in lists.values()) == 24  # the cases with a selection
    for (window, case), (error, total, edge) in lists.items():
        assert error <= max(SLACK, LINE_SHARE * total), (platform, window, case, error, total)
        assert edge is None or 0 <= edge <= LINE_EDGE, (platform, window, case, edge)
