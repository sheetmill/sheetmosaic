"""The capture suite ``wrap_spaces`` (the space at a break, and a default column, in the rows Excel
fits on opening, ARCHITECTURE.md §4.7), without Excel.

The workbooks are built and laid out with sheetmosaic, whose row heights are compared with Excel's
in ``tests/captures/wrap_spaces.tsv`` (Excel for Mac) and
``tests/captures/windows/wrap_spaces.tsv`` (Excel for Windows).
"""

import pytest
from capture import wrap_spaces as suite

import sheetmosaic
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "wrap_spaces.tsv",
}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("wrap_spaces")
    return {column.key: suite.build_one(column, folder) for column in suite.COLUMN_LIST}


def test_each_case_is_built_as_described(built):
    import xlformat

    names = []
    for column in suite.COLUMN_LIST:
        sheet = sheetmosaic.read(built[column.key], platform=column.platform)
        assert (sheet.columns[0].width is not None) == column.stated
        for row, case in enumerate(suite.cases(column), 1):
            assert sheet.cell(row, 1).value == case.text, case.name
            names.append(case.name)
            if column.key == "w_again":
                continue
            first, second, _ = case.text.split(" ")
            width = xlformat.text_width(
                f"{first} {second}", xlformat.Font(*column.cell), platform=column.platform
            )
            scale = 4 / 3 if column.platform == "windows" else 1
            assert round(width * scale, 9) == case.target, case.name
    assert len(names) == len(set(names)) == 413


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_sheetmosaic_fits_the_rows_excel_fits(built, platform):
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"not captured yet: {path.name} on {platform}")
    lines = [r for r in path.read_text(encoding="utf-8").splitlines() if not r.startswith("# ")]
    header = lines[0].split("\t")
    records = [dict(zip(header, line.split("\t"), strict=True)) for line in lines[1:]]
    assert len(records) == 413
    laid = {key: sheetmosaic.read(p, platform=platform).layout("excel") for key, p in built.items()}
    differ = {
        r["name"]
        for r in records
        if laid[r["column"]].rows[int(r["row"]) - 1].height_pt != float(r["height"])
    }
    REPORT[f"wrap_spaces ({platform})"] = (
        f"wrap_spaces, Excel for {'Mac' if platform == 'mac' else 'Windows'}: "
        f"{len(records) - len(differ)} of {len(records)} rows as Excel fits them"
    )
    assert differ == set()
