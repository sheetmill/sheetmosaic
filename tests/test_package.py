import re
import zipfile

import openpyxl
import pytest

import sheetmosaic
from sheetmosaic._package import relationships, worksheet_parts
from tests.workbooks import replace_once, rewrite, save


@pytest.fixture
def two_sheets(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "First"
    wb.create_sheet("Second sheet")
    return save(wb, tmp_path / "two.xlsx")


def test_worksheet_parts(two_sheets):
    with zipfile.ZipFile(two_sheets) as archive:
        assert worksheet_parts(archive) == {
            "First": "xl/worksheets/sheet1.xml",
            "Second sheet": "xl/worksheets/sheet2.xml",
        }


def test_relative_targets(two_sheets):
    # openpyxl writes absolute targets; Excel writes them relative to the workbook part.
    rels = "xl/_rels/workbook.xml.rels"
    rewrite(two_sheets, rels, replace_once("/xl/worksheets/sheet1.xml", "worksheets/sheet1.xml"))
    rewrite(
        two_sheets, rels, replace_once("/xl/worksheets/sheet2.xml", "x/../worksheets/sheet2.xml")
    )
    with zipfile.ZipFile(two_sheets) as archive:
        assert worksheet_parts(archive) == {
            "First": "xl/worksheets/sheet1.xml",
            "Second sheet": "xl/worksheets/sheet2.xml",
        }


def test_part_without_relationships(two_sheets):
    with zipfile.ZipFile(two_sheets) as archive:
        assert relationships(archive, "xl/worksheets/sheet1.xml") == {}


def _repacked(path, edit):
    """The package at ``path`` rewritten: each part's bytes through ``edit(name, data)``, a part
    it returns ``None`` for left out."""
    with zipfile.ZipFile(path) as archive:
        items = [(info.filename, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in items:
            data = edit(name, data)
            if data is not None:
                archive.writestr(name, data)
    return path


def _workbook(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    from tests.workbooks import save

    wb = openpyxl.Workbook()
    wb.active["A1"], wb.active["B2"] = "text", 12.5
    return save(wb, tmp_path / "book.xlsx")


def test_a_workbook_without_a_styles_part_is_read_in_the_default_format(tmp_path):
    # Writers that keep only what is needed leave the styles part out; Excel opens such a file.
    def edit(name, data):
        if name == "xl/styles.xml":
            return None
        if name in ("xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
            text = data.decode()
            text = re.sub(r'<Relationship [^>]*Target="/?(xl/)?styles\.xml"/>', "", text)
            return re.sub(r'<Override [^>]*PartName="/xl/styles\.xml"[^>]*/>', "", text).encode()
        if name.startswith("xl/worksheets/"):
            return re.sub(rb' s="\d+"', b"", data)
        return data

    path = _repacked(_workbook(tmp_path), edit)
    with zipfile.ZipFile(path) as archive:
        assert "xl/styles.xml" not in archive.namelist()
    sheet = sheetmosaic.read(path)
    assert (sheet.cell(1, 1).value, sheet.cell(2, 2).value) == ("text", 12.5)
    assert sheet.cell(1, 1).style == sheet.cell(2, 1).style
    assert "12.5" in sheetmosaic.render(sheet.layout("characters"), "text")


_TRANSITIONAL = re.compile(
    rb"http://schemas\.openxmlformats\.org/(spreadsheetml|drawingml|officeDocument)/2006/"
)


def test_a_strict_workbook_is_read_as_its_transitional_form(tmp_path):
    # ISO/IEC 29500 Strict names each namespace and relationship type under purl.oclc.org; Excel
    # opens and saves either form.
    plain = sheetmosaic.read(_workbook(tmp_path))
    strict = tmp_path / "strict"
    strict.mkdir()
    path = _repacked(
        _workbook(strict),
        lambda name, data: _TRANSITIONAL.sub(rb"http://purl.oclc.org/ooxml/\1/", data),
    )
    with zipfile.ZipFile(path) as archive:
        assert b"purl.oclc.org/ooxml/spreadsheetml/main" in archive.read("xl/workbook.xml")
    with sheetmosaic.open(path) as book:
        assert [(i.name, i.kind) for i in book.sheets] == [("Sheet", "worksheet")]
    sheet = sheetmosaic.read(path)
    assert [[c.value for c in row] for row in sheet.cells] == [
        [c.value for c in row] for row in plain.cells
    ]
    assert sheet.notices == plain.notices


def test_a_strict_workbooks_formats_print_areas_and_breaks_read_as_its_transitional_forms(
    tmp_path,
):
    # A differential format's font is read from its XML children, whose Strict names differ;
    # print areas and breaks come through the reader, which takes either form.
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font
    from openpyxl.worksheet.pagebreak import Break

    def build(folder):
        wb = openpyxl.Workbook()
        ws = wb.active
        for row in range(1, 6):
            ws.cell(row, 1, row)
        rule = CellIsRule(operator="greaterThan", formula=["2"], font=Font(bold=True, i=True))
        ws.conditional_formatting.add("A1:A5", rule)
        ws.print_area = "A1:A4"
        ws.row_breaks.append(Break(id=2))
        return save(wb, folder / "book.xlsx")

    strict = tmp_path / "strict"
    strict.mkdir()
    path = _repacked(
        build(strict),
        lambda name, data: _TRANSITIONAL.sub(rb"http://purl.oclc.org/ooxml/\1/", data),
    )
    for source in (build(tmp_path), path):
        sheet = sheetmosaic.read(source)
        fonts = [c.display_style.font for c in sheet.layout("excel").rows[3].cells[:1]]
        assert [(f.bold, f.italic) for f in fonts] == [(True, True)], source
        assert (sheet.print_areas, sheet.row_breaks) == (
            (sheetmosaic.CellRange.parse("A1:A4"),),
            (2,),
        )
