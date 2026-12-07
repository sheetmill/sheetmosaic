"""The screen suite ``cf_package`` (how Excel reads the conditional format extension,
ARCHITECTURE.md §4.21), without Excel.

Each group's workbook is built and read with sheetmosaic. Excel for Mac and Excel for Windows open
every group's file (``tests/captures/cf_package.tsv``, ``tests/captures/windows/cf_package.tsv``)
and agree. Excel reads the extension's rules only
under the URI as Excel writes it: in ``uri_exact`` alone C4 is red, as sheetmosaic draws it. Excel
joins a base data bar with its extension half whatever the case of the ``x14:id``: both ``id``
groups draw the extension's bar (solid, 0 to 100 % of the room), and so does sheetmosaic, whose
reader, xlio, joins the pair as Excel does.
"""

import pytest
from capture import cf_package as suite

import sheetmosaic

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_package.tsv",
}


def _captured(platform):
    rows = [
        line.split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    return [dict(zip(rows[0], r, strict=True)) for r in rows[1:]]


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("cf_package")
    return {g: suite.build(folder / f"{g}.xlsx", g) and folder / f"{g}.xlsx" for g in suite.GROUPS}


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_excel_reads_the_extension_only_under_its_own_uri_as_sheetmosaic_does(built, platform):
    red = {r["group"] for r in _captured(platform) if r["display_fill"] == "255,0,0"}
    assert red == {"uri_exact"}
    for group in suite.URI_GROUPS:
        rendered = sheetmosaic.read(built[group], platform=platform).layout("excel")
        assert (rendered.cell(4, 3).display_style.fill == "FF0000") == (group in red), group


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_excel_joins_a_bar_and_its_extension_whatever_the_case_of_the_id(built, platform):
    records = [r for r in _captured(platform) if r["group"] in suite.ID_GROUPS]
    for group in suite.ID_GROUPS:
        mine = [r for r in records if r["group"] == group]
        # the extension's bar: none at the minimum, the full room at the maximum, one color
        assert mine[0]["drawn_right"] == "", group
        left, right = float(mine[2]["drawn_left"]), float(mine[2]["drawn_right"])
        unit = left  # one unit in, as cf_bars shows; the room is the inside less two units
        assert right - left == pytest.approx(float(mine[2]["inside_width"]) - 2 * unit), group
        assert mine[2]["color_start"] == mine[2]["color_end"], group
    bars = {}
    for group in suite.ID_GROUPS:
        rendered = sheetmosaic.read(built[group], platform=platform).layout("excel")
        bars[group] = [rendered.cell(r, 3).data_bar for r in suite.BAR_ROWS]
    exact = bars["id_exact"]  # the extension's bar, as Excel draws it
    assert exact[0].length == 0
    assert [(b.start, b.end, b.gradient) for b in exact[1:]] == [(0, 0.5, False), (0, 1, False)]
    assert bars["id_case"] == exact
