"""The screen suite ``cf_bars`` (Excel 2007 data bars, ARCHITECTURE.md §4.21), without Excel.

The workbook is built and laid out with sheetmosaic. On both platforms Excel draws a bar from one
unit inside the cell's inside left and top edges (a point on the Mac, a device pixel, 0.75 pt, on
Windows), in a room the inside width less two units, ending two units above the inside bottom.
sheetmosaic's ``DataBarDraw.length`` times that room, rounded to a whole unit with a half rounded
up, must be the bar Excel draws, in ``tests/captures/cf_bars.tsv`` (Excel for Mac) and
``tests/captures/windows/cf_bars.tsv``; a cell without a bar has none, or a length of 0.
"""

import math

import pytest
from capture import cf_bars as suite

import sheetmosaic

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": (suite.OUTPUT, 1.0),
    "windows": (suite.ROOT / "tests" / "captures" / "windows" / "cf_bars.tsv", 0.75),
}
"""Each platform's capture and its unit in points."""


def _position(cell):
    """``"F12"`` as (12, 6)."""
    letters = cell.rstrip("0123456789")
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    return int(cell[len(letters) :]), column


def _captured(platform):
    path, _ = CAPTURES[platform]
    rows = [
        line.split("\t")
        for line in path.read_text(encoding="utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    return [dict(zip(rows[0], r, strict=True)) for r in rows[1:]]


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_bars") / "cf_bars.xlsx"
    suite.build(path)
    return path


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_bar_is_as_long_as_sheetmosaic_makes_it(built, platform):
    _, unit = CAPTURES[platform]
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    wrong = []
    for record in _captured(platform):
        bar = rendered.cell(*_position(record["cell"])).data_bar
        if not record["bar_right"]:
            assert bar is None or bar.length == 0, record["cell"]
            continue
        assert float(record["bar_left"]) == unit, record["cell"]
        assert float(record["bar_top"]) == unit, record["cell"]
        assert float(record["inside_height"]) - float(record["bar_bottom"]) == 2 * unit
        room = float(record["inside_width"]) - 2 * unit
        drawn = float(record["bar_right"]) - float(record["bar_left"])
        assert bar is not None, record["cell"]
        rounded = math.floor(bar.length * room / unit + 0.5) * unit  # whole units, a half up
        if not math.isclose(rounded, drawn):
            wrong.append((record["cell"], bar.length * room, drawn))
    assert wrong == []


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_bar_fades_from_its_color(built, platform):
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    for record in _captured(platform):
        if not record["bar_right"]:
            continue
        bar = rendered.cell(*_position(record["cell"])).data_bar
        start = [int(record["color_start"][i : i + 2], 16) for i in (0, 2, 4)]
        ours = [int(bar.color[i : i + 2], 16) for i in (0, 2, 4)]
        assert max(abs(a - b) for a, b in zip(start, ours, strict=True)) <= 8, record["cell"]
        assert bar.gradient


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_shared_box_is_the_bar_excel_draws(built, platform):
    # bar_box from the column's and row's own sizes: the captured bar, offset by the gridline.
    from sheetmosaic._conditional_model import bar_box

    _, unit = CAPTURES[platform]
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    widths = {c.index: c.width_pt for c in rendered.columns}
    heights = {r.index: r.height_pt for r in rendered.rows}
    for record in _captured(platform):
        row, column = _position(record["cell"])
        bar = rendered.cell(row, column).data_bar
        box = bar_box(bar, widths[column], heights[row], platform) if bar else None
        if not record["bar_right"]:
            assert box is None, record["cell"]
            continue
        found = tuple(float(record[k]) + unit for k in ("bar_left", "bar_top"))
        size = (
            float(record["bar_right"]) - float(record["bar_left"]),
            float(record["bar_bottom"]) - float(record["bar_top"]),
        )
        assert box == pytest.approx((*found, *size)), record["cell"]
