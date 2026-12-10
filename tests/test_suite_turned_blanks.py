"""The capture suite ``turned_blanks`` (what a fitted turned row counts of a number format's padding
and of control characters, ARCHITECTURE.md §4.17), without Excel.

The workbook is built and laid out with sheetmosaic, whose row heights are compared with Excel's in
``tests/captures/turned_blanks.tsv`` (Excel for Mac) and
``tests/captures/windows/turned_blanks.tsv`` (Excel for Windows). The reading of Excel's answer
runs on a synthetic answer.
"""

import csv

import pytest
from capture import turned_blanks as suite

import sheetmosaic
from tests.capture_report import REPORT

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "turned_blanks.tsv",
}


A_PIXEL_SHORT = tuple(
    f"90 Verdana 11 text first_x{code}_second" for code in ("000A", "0009", "000D")
)
"""Rows on Windows a pixel taller in Excel: the character's width takes the line past one more step
of autofit's long-text bonus, which is taken here for the text without it."""
ANGLED = {"mac": 2.0, "windows": 3.0}
"""The 45-degree rule is a fit in points (§4.17): of the 82 rows, more than half are within 1 pt
on both platforms and the worst this far off."""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    return suite.build(tmp_path_factory.mktemp("turned_blanks"))


def captured(platform):
    """Excel's row height for each case, by name."""
    with CAPTURES[platform].open(encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        rows = list(csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE))
    assert [r["name"] for r in rows] == [c.name for c in suite.CASES]
    assert all(r["applied"] == r["font"] for r in rows)
    return {r["name"]: float(r["height"]) for r in rows}


def test_each_case_is_built_as_described(built):
    sheet = sheetmosaic.read(built)
    assert len({case.name for case in suite.CASES}) == len(suite.CASES) == 328
    for row, case in enumerate(suite.CASES, 1):
        cell = sheet.cell(row, 1)
        assert (cell.font.name, cell.font.size) == (case.face, case.size), case.name
        assert cell.style.rotation == case.rotation, case.name
        if not case.kind.startswith("accounting"):  # stored by a built-in id, spelled otherwise
            assert cell.number_format == suite.FORMATS[case.kind], case.name
        value = case.value.replace("_x000D_", "\r") if isinstance(case.value, str) else case.value
        assert cell.value == value, case.name


def test_an_answer_reads_into_records(tmp_path):
    answer = tmp_path / "answer.tsv"
    lines = ["# excel: 16.115 (test), en_US", "# captured: 2026-12-10"]
    lines += [f"{suite.WORKBOOK}\t{k}\tArial\t11.0\t15.0" for k in range(1, len(suite.CASES) + 1)]
    answer.write_text("\n".join(lines) + "\n", encoding="utf-8")
    out = tmp_path / "turned_blanks.tsv"
    suite.write(answer, out)
    rows = [r for r in out.read_text(encoding="utf-8").splitlines() if not r.startswith("#")]
    assert rows[0].split("\t") == list(suite.COLUMNS)
    assert len(rows) == len(suite.CASES) + 1
    with pytest.raises(ValueError, match="expected"):
        suite.records("\n".join(lines[:-1]))


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_sheetmosaic_fits_the_rows_excel_fits(built, platform):
    excel = captured(platform)
    rows = sheetmosaic.read(built, platform=platform).layout("excel").rows
    off = {c.name: rows[k].height_pt - excel[c.name] for k, c in enumerate(suite.CASES)}
    upright = [c.name for c in suite.CASES if c.rotation != 45]
    differ = {name: off[name] for name in upright if off[name]}
    assert differ == (dict.fromkeys(A_PIXEL_SHORT, -0.75) if platform == "windows" else {})
    angled = [abs(off[c.name]) for c in suite.CASES if c.rotation == 45]
    assert max(angled) <= ANGLED[platform]
    REPORT[f"turned_blanks ({platform})"] = (
        f"turned_blanks, Excel for {'Mac' if platform == 'mac' else 'Windows'}: "
        f"{len(upright) - len(differ)} of {len(upright)} rows at 90 and -90 degrees as Excel fits "
        f"them, {len(differ)} known deviations; {len(angled)} at 45 within {max(angled):g} pt"
    )


@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_turned_carriage_return_is_laid_out(tmp_path, platform):
    # autofit's measure refuses the character, which the sheet's layout once passed on.
    import openpyxl
    from openpyxl.styles import Alignment

    wb = openpyxl.Workbook()
    for k, text in enumerate(("a_x000D_b", "ab"), 1):
        wb.active.cell(k, 1, text).alignment = Alignment(textRotation=90)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    rows = sheetmosaic.read(path, platform=platform).layout("excel").rows
    assert rows[0].height_pt == rows[1].height_pt  # no width in Calibri
