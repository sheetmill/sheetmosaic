"""The capture suite ``shape_text`` (where Excel draws the lines of text in shapes, §4.22), without
Excel.

The two workbooks are built and laid out with sheetmosaic; each shape's lines (``ShapeDraw.text``)
are compared with the lines of ink the capture measured in its region, in
``tests/captures/shape_text.tsv`` (Excel for Mac) and ``tests/captures/windows/shape_text.tsv``
(Excel for Windows). The text is black capitals: a line's ink ends on its baseline (its ink's
left edge for text turned 90 degrees, its right edge turned 270).
"""

import csv
import statistics

import pytest
from capture import shape_text as suite

import sheetmosaic
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "shape_text.tsv",
}
BASELINE = {"mac": 0.55, "windows": 0.1}
"""The largest distance of a baseline from Excel's, in points, by platform. The median is 0.03 on
the Mac and 0.02 on Windows; 90% are within 0.53 on the Mac (a device pixel: Times New Roman 14's
and Courier New 14's lines, among others, a pixel above the ink) and 0.06 on Windows. Beyond the
bound, named in ``OUTLIERS``."""
EDGE = 1.6
"""The largest distance of a line's ink from its advances' ends, along the line, in points: a
capital's side bearing, up to 1.4 points at 14 points (median 0.55 on the Mac, 0.33 on Windows).
A word is wider than that, so a line that ends within it breaks where Excel breaks it."""
OUTLIERS = {
    ("mac", "shrunk"): 1.0,
    ("mac", "vertical 270"): 1.0,
    ("windows", "clipped"): 0.8,
    ("windows", "spilling"): 0.8,
    ("windows", "shrunk"): 0.8,
    ("windows", "vertical"): 0.4,
    ("windows", "vertical 270"): 0.55,
}
"""Cases with a baseline beyond ``BASELINE``, each with its own bound. ``shrunk``'s lines are
spaced by ``normAutofit``'s reduction, which xlformat's ``drawing_baselines`` does not take: each
is placed alone from where the layout puts its top (a point low on the Mac, a pixel high on
Windows for one line). Text turned 90 or 270 degrees is not put on the screen's grid (no capture of
where Excel puts it): up to a point off. On Windows the sixth of the long text's lines (``clipped``,
``spilling``) lies a pixel above the ink, one of the grid steps by which the rule itself misses a
few of xlformat's captured baselines."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("shape_text")
    return {path.stem.rsplit("_", 1)[1]: path for path in suite.build(folder)}


def captured(platform):
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


def drawn_lines(draw):
    """Each visible line's baseline and its start and end along the line, in sheet points.

    Level text runs across, its baseline a y; text turned 90 degrees runs down, its baseline an
    x on the ink's left; turned 270 it runs up, its baseline on the ink's right.
    """
    text = draw.text
    cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
    out = []
    for line in text.lines:
        if text.clip and line.baseline - line.runs[0].font.size / 2 > line.runs[0].clip[3]:
            continue  # cut: below the text box
        start, end = line.x, line.x + sum(r.width for r in line.runs)
        if text.rotation == 90:
            out.append((cx - line.baseline, cy + start, cy + end))
        elif text.rotation == 270:
            out.append((cx + line.baseline, cy - end, cy - start))
        else:
            out.append((cy + line.baseline, cx + start, cx + end))
    return out


def ink_lines(row):
    """Each line of ink as (baseline, start, end), as :func:`drawn_lines` gives them."""
    out = []
    for found in row["lines"].split(";"):
        left, top, right, bottom = map(float, found.split(","))
        if row["axis"] == "y":
            out.append((bottom, left, right))
        elif row["case"] == "vertical":
            out.append((left, top, bottom))
        else:
            out.append((right, top, bottom))
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_shape_text_breaks_and_places_lines_where_excel_does(built, platform):
    laid = {
        window: sheetmosaic.read(path, platform=platform, ref="A1:AK50").layout("excel")
        for window, path in built.items()
    }
    rows = captured(platform)
    assert len(rows) == len(suite.CASES)
    baselines, ends, outliers = [], [], 0
    for row in rows:
        shapes = laid[row["window"]].shapes
        [draw] = [s for s in shapes if s.shape.name.rsplit(" ", 1)[0] == row["case"]]
        got, want = drawn_lines(draw), ink_lines(row)
        assert len(got) == len(want), (row["case"], got, want)
        bound = OUTLIERS.get((platform, row["case"]), BASELINE[platform])
        outliers += (platform, row["case"]) in OUTLIERS
        for (base, start, end), (ink_base, ink_start, ink_end) in zip(got, want, strict=True):
            baselines.append(abs(base - ink_base))
            assert abs(base - ink_base) <= bound, (row["case"], base, ink_base)
            if row["axis"] == "y" or row["case"] == "vertical":
                ends += [abs(start - ink_start), abs(end - ink_end)]
                assert abs(start - ink_start) <= EDGE, (row["case"], start, ink_start)
                assert abs(end - ink_end) <= EDGE, (row["case"], end, ink_end)
    assert statistics.median(baselines) < 0.5
    REPORT[f"shape_text ({platform})"] = (
        f"shape_text, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(rows)} cases, "
        f"{len(baselines)} lines broken as Excel breaks them, baselines within "
        f"{max(baselines):.2f} pt (median {statistics.median(baselines):.2f}), line ends within "
        f"{max(ends):.2f} pt; {outliers} named outliers"
    )
