"""The capture suite ``shape_theme`` (theme-styled shapes and scheme colors as Excel draws them,
§4.22), without Excel.

The workbooks are built and laid out with sheetmosaic; each case's region is drawn in device
pixels as a screen draws it (``tests/shape_raster.py``) and sampled where the capture sampled
Excel's window (``tests/captures/shape_theme.tsv.gz`` for Excel for Mac,
``tests/captures/windows/shape_theme.tsv.gz`` for Excel for Windows), held to the metric of the
suite ``shape_effects`` (``tests/test_suite_shape_effects.py``): over the samples either side
shows as more than 4 levels from white, leaving out those within a device pixel of the shape's
box, the mean absolute error at most 4 levels of 255 and at most 2% of the samples off by more
than 32 levels in a channel.
"""

import csv
import gzip
import statistics

import pytest
from capture import shape_theme as suite

import sheetmosaic
from tests.capture_report import REPORT
from tests.test_suite_shape_effects import BAD, MAE, OFF, compared

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "shape_theme.tsv.gz",
}
REPORTED = {
    ("2007", "effect 3"),
    ("2007", "background 1002"),
}
"""Cases the layout draws approximately, each reported: the 2007 theme's third effect style is
3-D (``shape.effect``), its second background fill a path gradient whose focus lies off the
center (``shape.gradient``). Measured and listed, not held to the metric."""
_DIAGONAL = """Excel for Mac draws the diagonal connector about a device pixel below and right
of its geometry, where Excel for Windows and the layout draw it on it: across a line one or two
device pixels wide, the samples a pixel off miss the line (its color and width match)."""
OUTLIERS: dict[tuple[str, str, str], tuple[float, float]] = {
    ("mac", "2007", "default line"): (17.5, 0.33),
    ("mac", "current", "default line"): (12.0, 0.19),
    ("mac", "other", "default line"): (13.5, 0.19),
}
"""Cases past the metric, with their own bounds (mean error, share off) and reasons: the default
line on the Mac (``_DIAGONAL``), some 23 samples each."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("shape_theme")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


def results(built, platform):
    records = captured(platform)
    found = {}
    for window in suite.WINDOWS:
        book = sheetmosaic.read(built[window], platform=platform, ref="A1:AJ50")
        rendered = book.layout("excel")
        mine = [r for r in records if r["window"] == window]
        found |= {(window, case): v for case, v in compared(rendered, platform, mine).items()}
    return found


def captured(platform):
    with gzip.open(CAPTURES[platform], "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        return list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_theme_style_draws_as_excel_draws_it(built, platform):
    found = results(built, platform)
    assert len(found) == len(suite.WINDOWS) * len(suite.CASES)
    held = {k: v for k, v in found.items() if k not in REPORTED}
    for (window, case), (mae, bad, count) in held.items():
        most_mae, most_bad = OUTLIERS.get((platform, window, case), (MAE, BAD))
        # A filled case has some 500 samples; a line, only where the profiles cross it (16 to 25).
        assert count > 10, (platform, window, case, count)
        assert mae <= most_mae, (platform, window, case, round(mae, 2))
        assert bad <= most_bad, (platform, window, case, round(bad, 4))
    held = {k: v for k, v in held.items() if (platform, *k) not in OUTLIERS}
    worst = max(held.values(), key=lambda v: v[0])
    REPORT[f"shape_theme ({platform})"] = (
        f"shape_theme, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(held)} "
        f"cases drawn as Excel draws them, mean error at most {worst[0]:.2f} levels (median "
        f"{statistics.median(v[0] for v in held.values()):.2f}), at most "
        f"{max(v[1] for v in held.values()):.1%} of samples off by more than {OFF} but "
        f"{sum(k[0] == platform for k in OUTLIERS)} named outliers; {len(REPORTED)} reported "
        "cases measured"
    )


def test_every_case_is_drawn_and_only_the_approximated_ones_reported(built):
    """Each style and scheme color resolves; the 3-D effect and the off-center gradient are
    reported, nothing else."""
    expected = {"2007": {"shape.gradient", "shape.effect"}, "current": set(), "other": set()}
    for window in suite.WINDOWS:
        rendered = sheetmosaic.read(built[window], ref="A1:AJ50").layout("excel")
        assert len(rendered.shapes) == len(suite.CASES), window
        notices = sheetmosaic.notices(rendered, "html")
        assert {n.code for n in notices} == expected[window], window
        assert all(n.count == 1 for n in notices), window
