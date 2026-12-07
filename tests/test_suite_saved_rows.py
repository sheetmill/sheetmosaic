"""The capture suite ``saved_rows`` (the row heights Excel writes when it saves, §4.7), without
Excel: the workbook as described."""

import re
import zipfile

import pytest
from capture import saved_rows as suite

pytest.importorskip("openpyxl")


def test_each_row_is_written_as_rows_says(tmp_path):
    archive = zipfile.ZipFile(suite.build(tmp_path))
    sheet = archive.read("xl/worksheets/sheet1.xml").decode()
    rows = {int(m.group(1)): m.group(0) for m in re.finditer(r'<row r="(\d+)"[^>]*>', sheet)}
    assert sorted(rows) == list(range(1, len(suite.ROWS) + 1))
    for row, (name, _, _, _, height, custom) in enumerate(suite.ROWS, 1):
        assert ("customHeight" in rows[row]) is custom, name
        if height is None:
            assert "ht=" not in rows[row], name
        else:
            assert f'ht="{height:g}"' in rows[row], name
    fonts = re.findall(r'<name val="([^"]+)"', archive.read("xl/styles.xml").decode())
    assert "arial" in fonts
    assert "Arial" in fonts


SAVED = {
    "mac": [("", ""), ("26", ""), ("37", ""), ("25", ""), ("25", ""), ("16", ""), ("30", "1")],
    "windows": [
        ("", ""), ("26.25", ""), ("36", ""), ("25.5", ""), ("25.5", ""), ("15.75", ""), ("30", "1"),
    ],
}  # fmt: skip
"""Each row's ``ht`` and ``customHeight`` in the copy Excel saved, by platform."""


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_excel_saves_a_fitted_row_as_its_fit_without_custom_height(platform):
    # Excel writes the height it fitted a row to as the row's ht, without customHeight (none for
    # a row at the default height); keeps a custom row's ht and customHeight; and fits a cell in
    # "arial" as Arial (25 on the Mac, 25.5 on Windows), not as an unknown face. sheetmosaic's rows
    # are Excel's, the Tahoma 12 bold one included (16 on the Mac, 15.75 on Windows).
    import tempfile
    from pathlib import Path

    import sheetmosaic

    capture = (
        suite.OUTPUT if platform == "mac" else suite.ROOT / "tests/captures/windows/saved_rows.tsv"
    )
    lines = [x for x in capture.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    header = lines[0].split("\t")
    rows = [dict(zip(header, x.split("\t"), strict=True)) for x in lines[1:]]
    assert [(r["saved_ht"], r["saved_custom"]) for r in rows] == SAVED[platform]
    with tempfile.TemporaryDirectory() as tmp:
        layout = sheetmosaic.read(suite.build(Path(tmp)), platform=platform).layout("excel")
    ours = [r.height_pt for r in layout.rows]
    excel = [float(r["saved_ht"] or 15) for r in rows]
    assert ours == excel
    assert ours[5] == (16.0 if platform == "mac" else 15.75)  # Tahoma 12 bold, fitted
