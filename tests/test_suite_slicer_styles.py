"""The capture suite ``slicer_styles`` (slicers and timelines in custom styles), without Excel.

Each slicer is laid out as the reader and the layout draw it and its colors compared with the
capture's at the points ``tests/test_suite_slicers.py`` samples (its header's line, each button's
border and face), and at its header's band and its background below its buttons.
"""

import pytest

pytest.importorskip("openpyxl")

from capture import slicer_styles as suite

from tests.capture_report import REPORT
from tests.test_suite_slicers import (
    _close,
    _inside,
    _painted,
    _samples,
    _timeline_samples,
    regions,
)

SHEET = {"FFFFFF", "D4D4D4", "E0E0E0"}
"""What shows where a clear timeline paints nothing: the paper, or a gridline (the Mac's and
Windows' grays)."""
CAPTURES = {
    "mac": suite.OUTPUTS["slicers"],
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "slicer_styles.tsv.gz",
}
TIMELINES = {
    "mac": suite.OUTPUTS["timelines"],
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "timeline_styles.tsv.gz",
}


@pytest.fixture(scope="module")
def drawn(tmp_path_factory):
    """Each slicer as the layout draws it, by platform and (window, slicer)."""
    import sheetmosaic

    folder = tmp_path_factory.mktemp("slicer_styles")
    out = {}
    paths = dict(zip(suite.WINDOWS, suite.build(folder), strict=True))
    for platform in CAPTURES:
        for window in suite.WINDOWS:
            rendered = sheetmosaic.read(paths[window], sheet="Sheet", platform=platform)
            laid = rendered.layout("excel")
            for draw in (*laid.slicers, *laid.timelines):
                name = draw.slicer.name if hasattr(draw, "slicer") else draw.timeline.name
                out[(platform, window, name)] = draw
    return out


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_every_custom_slicer_style_is_drawn_as_excel_draws_it(platform, drawn):
    found, corner = regions(CAPTURES[platform], "slicer")
    differ, count = {}, 0
    for (window, slicer), grid in found.items():
        draw = drawn[(platform, window, slicer)]
        bx, by, scale = corner[(window, slicer)]
        points = _samples(draw, platform)
        points["header band"] = (draw.width / 2, 4.0)
        points["background"] = (draw.width / 2, draw.height - 6.0)
        for part, (x, y) in points.items():
            mine = _painted(draw, x, y)
            px, py = round(bx + x * scale), round(by + y * scale)
            theirs = [grid[py + d][px] for d in (-1, 0, 1)]
            count += 1
            if not any(_close(mine, t) for t in theirs):
                differ[(window, slicer, part)] = (mine, theirs[1])
    assert not differ, differ
    REPORT[f"slicer_styles ({platform})"] = (
        f"slicer_styles, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(found)} "
        f"slicers in custom styles, {count} points of their parts drawn in Excel's colors"
    )


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(TIMELINES))
def test_every_custom_timeline_style_is_drawn_as_excel_draws_it(platform, drawn):
    found, corner = regions(TIMELINES[platform], "timeline")
    differ, count = {}, 0
    for (window, name), grid in found.items():
        draw = drawn[(platform, window, name)]
        bx, by, scale = corner[(window, name)]
        points = _timeline_samples(draw, platform)
        points["background"] = (draw.width / 2, draw.height - 6.0)
        for part, (x, y) in points.items():
            mine = _painted(draw, x, y)
            px, py = round(bx + x * scale), round(by + y * scale)
            theirs = [grid[py + d][px] for d in (-1, 0, 1)]
            count += 1
            clear = not any(_inside(p.path, x, y) for p in draw.parts)
            if clear and theirs[1] in SHEET:
                continue
            if not any(_close(mine, t) for t in theirs):
                differ[(window, name, part)] = (mine, theirs[1])
    assert not differ, differ
    REPORT[f"timeline_styles ({platform})"] = (
        f"timeline_styles, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {len(found)} "
        f"timelines in custom styles, {count} points of their parts drawn in Excel's colors"
    )


def test_excel_refuses_a_custom_timeline_style_of_the_timelines_own_elements():
    """As [MS-XLSX] describes them, written beside the whole and the header (``slicer_styles``'
    window ``timelines_items``): Excel refuses the workbook on opening."""
    for path in TIMELINES.values():
        if path.exists():
            import gzip

            with gzip.open(path, "rt", encoding="utf-8") as lines:
                rows = lines.read().splitlines()
            refused = [r for r in rows if r.startswith("timelines_items\t")]
            assert refused, path
            assert all("\trefused: " in r for r in refused), path


def test_excel_opens_a_custom_timeline_style_saved_as_excel_saves_it():
    """The same styles with the timeline's own elements in ``x15:dxfs`` (window
    ``timelines_saved``): Excel opens the workbook and draws them on both platforms."""
    import gzip

    for path in TIMELINES.values():
        with gzip.open(path, "rt", encoding="utf-8") as lines:
            rows = [r for r in lines.read().splitlines() if r.startswith("timelines_saved\t")]
        assert rows, path
        assert not any("\trefused: " in r for r in rows), path
