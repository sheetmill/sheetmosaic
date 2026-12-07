"""The capture suite ``cf_scales`` (the colors color scales give, ARCHITECTURE.md §4.21), without
Excel.

The workbook is built and laid out with sheetmosaic, whose displayed fill for every value cell must
be the one Excel displays in ``tests/captures/cf_scales.tsv`` (Excel for Mac) and
``tests/captures/windows/cf_scales.tsv``, exactly: no fill reads as white.
"""

import pytest
from capture import cf_scales as suite

import sheetmosaic

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_scales.tsv",
}


def _captured(platform):
    rows = [
        line.split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    return {r[2]: dict(zip(rows[0], r, strict=True)) for r in rows[1:]}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    return suite.build(tmp_path_factory.mktemp("cf_scales") / suite.WORKBOOK)


def _rgb(color):
    return ",".join(str(int(color[i : i + 2], 16)) for i in (0, 2, 4)) if color else "255,255,255"


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_sheetmosaic_colors_each_cell_as_excel_does(built, platform):
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    ours = {}
    for case in suite.CASES:
        row = suite.row_of(case)
        for k, cell in enumerate(suite.cells_of(case)):
            ours[cell] = _rgb(rendered.cell(row, suite.FIRST + k).display_style.fill)
    assert ours == {cell: record["fill"] for cell, record in captured.items()}
    assert not [n for n in rendered.notices if n.code.startswith("cf")]
