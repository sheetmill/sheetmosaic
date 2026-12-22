"""The capture suite ``wrap_past_ascii`` (fitted wrapped rows whose line holds a character outside
ASCII, ARCHITECTURE.md §4.7), without Excel.

The workbooks are built and laid out with sheetmosaic, whose row heights are compared with Excel's
in ``tests/captures/wrap_past_ascii.tsv`` (Excel for Mac) and
``tests/captures/windows/wrap_past_ascii.tsv`` (Excel for Windows) once they exist.
"""

import pytest
from capture import wrap_past_ascii as suite

import sheetmosaic
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "wrap_past_ascii.tsv",
}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("wrap_past_ascii")
    return {column.key: suite.build_one(column, folder) for column in suite.COLUMN_LIST}


def test_each_case_is_built_as_described(built):
    names = []
    for column in suite.COLUMN_LIST:
        sheet = sheetmosaic.read(built[column.key])
        assert (sheet.normal_font.name, sheet.normal_font.size) == column.normal
        for row, case in enumerate(suite.cases(column), 1):
            cell = sheet.cell(row, 1)
            assert (cell.font.name, cell.font.size) == column.cell, case.name
            assert cell.value == case.text, case.name
            assert cell.style.wrap, case.name
            assert case.text.isascii() == (case.variant in suite.TWINS), case.name
            if case.variant not in suite.TWINS:
                assert suite.autofit(column, case.text) == case.target, case.name
            names.append(case.name)
    assert len(names) == len(set(names)) == 418


def test_one_line_is_its_columns_width_and_its_beginning_a_point_wider():
    column = suite.COLUMN_LIST[0]
    (case,) = [c for c in suite.cases(column) if c.name == "m_carlito dash 360"]
    assert (len(case.text), suite.autofit(column, case.text)) == (75, 360.0)
    assert suite.autofit(column, case.text[:72]) == 361.0


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_sheetmosaic_fits_the_rows_excel_fits(built, platform):
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"not captured yet: {path.name} on {platform}")
    lines = [r for r in path.read_text(encoding="utf-8").splitlines() if not r.startswith("# ")]
    header = lines[0].split("\t")
    records = [dict(zip(header, line.split("\t"), strict=True)) for line in lines[1:]]
    assert len(records) == 418
    laid = {key: sheetmosaic.read(p, platform=platform).layout("excel") for key, p in built.items()}
    differ = {
        r["name"]
        for r in records
        if laid[r["column"]].rows[int(r["row"]) - 1].height_pt != float(r["height"])
    }
    REPORT[f"wrap_past_ascii ({platform})"] = (
        f"wrap_past_ascii, Excel for {'Mac' if platform == 'mac' else 'Windows'}: "
        f"{len(records) - len(differ)} of {len(records)} rows as Excel fits them"
    )
    assert differ == set()
