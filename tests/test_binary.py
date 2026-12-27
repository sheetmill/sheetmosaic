"""Binary workbooks (``.xlsb``): shown as the same workbook saved as ``.xlsx`` is.

``tests/files/binary_twins.tar.xz`` holds workbooks Excel for Mac saved in both formats, and
``windows_twins.tar.xz`` the same as Excel for Windows saved them, from the tests of xlio, which
reads the format. Its https://github.com/sheetmill/xlio/blob/v0.13.0/CAPTURING.md
says how they were made, under ``binary_twins`` and ``binary_pivots`` (the Mac's) and
``windows_twins``. What Excel itself leaves out of the binary file is listed
here; what a binary file holds that xlio does not read is written by hand, record by record.
"""

import dataclasses
import re
import struct
import zipfile

import pytest
import xlio

import sheetmosaic
from sheetmosaic import LimitError, PackageError, ReadLimits, _cf_period
from sheetmosaic.backends import backend_names
from tests import binary

KNOWN = {
    (
        "windows",
        "controls",
        "html",
    ): "Excel leaves the controls' properties parts out of a binary workbook: "
    "a drop-down's and a list box's arrow is as wide as of a control kept in VML alone (§4.25)",
}
"""Outputs that differ between the twins, and why."""


@pytest.fixture(scope="module")
def twins(tmp_path_factory):
    return binary.twins(tmp_path_factory.mktemp("binary"))


def _twin(twins, name):
    return next(b for a, b in twins if a.stem == name)


def _outputs(path, platform):
    """Every sheet in every output, with its notices, and the sheet list."""
    out = {}
    with sheetmosaic.open(path, platform=platform) as book:
        out["", "sheets"] = book.sheets
        for info in book.sheets:
            if not info.readable:
                continue
            sheet = book.sheet(info.name)
            for name in backend_names():
                shown = sheetmosaic.render(sheet, name, on_notice="ignore")
                out[info.name, name] = shown
                out[info.name, name + " notices"] = sheetmosaic.notices(sheet, name)
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("archive", [binary.ARCHIVE, binary.WINDOWS_ARCHIVE], ids=lambda a: a.stem)
def test_a_binary_workbook_shows_as_its_xlsx_twin(tmp_path, archive, platform, monkeypatch):
    pytest.importorskip("rich")
    now = _cf_period.now()
    monkeypatch.setattr(_cf_period, "now", lambda: now)
    found = set()
    compared = 0
    pairs = binary.twins(tmp_path, archive)
    for xlsx, xlsb in pairs:
        a, b = _outputs(xlsx, platform), _outputs(xlsb, platform)
        assert a.keys() == b.keys()
        compared += len(a)
        found |= {(xlsx.stem, output) for (_, output) in a if a[_, output] != b[_, output]}
    assert {(platform, *f) for f in found} == {k for k in KNOWN if k[0] == platform}
    assert len(pairs) == 18
    assert compared > 700


def _with_records(twins, tmp_path, added, name="cells", part="xl/worksheets/sheet1.bin"):
    source = _twin(twins, name)
    with zipfile.ZipFile(source) as archive:
        data = binary.before(archive.read(part), binary.END_SHEET, added)
    return binary.with_part(source, tmp_path / "book.xlsb", part, [data])


def _codes(path):
    with sheetmosaic.open(path) as book:
        sheet = book.sheet(book.sheet_names[0])
        return {n.code: n.count for n in sheetmosaic.notices(sheet, "html")}


@pytest.mark.parametrize(
    ("records", "code"),
    [
        pytest.param(((638, b""), (639, b"\0" * 8), (640, b"")), "drawing.ole", id="objects"),
        pytest.param(((35, b"\0" * 4), (9000, b""), (36, b"")), "sheet.unknown_extension",
                     id="a later version's"),
        pytest.param(((9000, b"\0"),), "sheet.unknown_element", id="an unknown record"),
        pytest.param(((500, b"\0" * 4), (501, b"")), None, id="scenarios"),
        pytest.param(((594, b"\0" * 4), (595, b"")), None, id="smart tags"),
        pytest.param(((422, b"\0" * 4), (425, b"")), None, id="custom views"),
    ],
)  # fmt: skip
def test_what_is_not_read_is_reported_where_an_xlsx_files_is(twins, tmp_path, records, code):
    """As ``tests/test_notices.py`` has the same elements in an ``.xlsx``: reported or silent."""
    plain = _codes(_twin(twins, "cells"))
    added = b"".join(binary.record(kind, data) for kind, data in records)
    found = _codes(_with_records(twins, tmp_path, added))
    assert found == (plain if code is None else {**plain, code: 1})


def _notices(path, code, ref=None, **options):
    with sheetmosaic.open(path, **options) as book:
        return [n for n in book.sheet(book.sheet_names[0], ref=ref).notices if n.code == code]


def test_objects_are_counted_one_by_one(twins, tmp_path):
    one = binary.record(639, b"\0" * 8)
    added = binary.record(638) + one * 3 + binary.record(640)
    (notice,) = _notices(_with_records(twins, tmp_path, added), "drawing.ole")
    assert notice.count == 3


def test_an_extension_is_named_by_its_uri_else_by_its_first_record(twins, tmp_path, monkeypatch):
    def extension(kind):
        return binary.record(35, b"\0" * 4) + binary.record(kind) + binary.record(36)

    code = "sheet.unknown_extension"
    # web extensions: silent in an .xlsx, whose URI for them xlio gives
    assert not _notices(_with_records(twins, tmp_path, extension(2068)), code)
    # one whose URI is of none the reader knows is named by it, as in an .xlsx
    (notice,) = _notices(_with_records(twins, tmp_path, extension(2091)), code)
    assert notice.context == {"uri": "{140A7094-0E35-4892-8432-C4D2E57EDEB5}"}
    path = _with_records(twins, tmp_path, extension(9000) * 2 + extension(9001))
    first, second = _notices(path, code)
    assert (first.count, first.context, second.context) == (
        2,
        {"record": "9000"},
        {"record": "9001"},
    )
    assert first.message.endswith("its first record of type 9000, in a binary workbook")
    # a kind of file xlio comes to read and this does not know: said without a name for it
    real = xlio.Workbook.__init__

    def another_kind(self, *arguments, **options):
        real(self, *arguments, **options)
        self.format = "another"

    monkeypatch.setattr(xlio.Workbook, "__init__", another_kind)
    first, _ = _notices(path, code)
    assert first.message.endswith("its first record of type 9000, in the workbook")


def test_a_formula_not_read_is_reported_only_where_excel_would_compute_it(twins, tmp_path):
    source, part = _twin(twins, "cells"), "xl/worksheets/sheet1.bin"
    unread = binary.row(0) + binary.formula_cell(0, b"\x1c\x99", 7.0)  # an error of no kind
    with zipfile.ZipFile(source) as archive:
        records = list(binary.records(archive.read(part)))
    kinds = [kind for kind, _ in records]
    first, last = kinds.index(binary.BEGIN_CELLS), kinds.index(binary.END_CELLS)
    head, tail = (
        b"".join(binary.record(*r) for r in part) for part in (records[: first + 1], records[last:])
    )
    path = binary.with_part(source, tmp_path / "book.xlsb", part, [head, unread, tail])
    for mode, count in (("excel", None), ("full", 1)):
        with sheetmosaic.open(path, recalc_on_load=mode) as book:
            sheet = book.sheet(book.sheet_names[0])
        assert sheet.cell(1, 1).value == 7
        found = {n.code: n for n in sheet.notices}
        assert ("value.not_computed" in found) == (count is not None)
        if count:
            notice = found["value.not_computed"]
            assert (notice.count, [str(r) for r in notice.cells]) == (count, ["A1"])
    assert not _notices(path, "value.not_computed", ref="B2:C3", recalc_on_load="full")


def _long_formulas(twins, target, cells):
    """``links`` with ``cells`` formulas on each sheet, each of 250 names of 200 characters: 1.5 KB
    as stored, 50 KB as text."""
    source = _twin(twins, "links")
    tokens = b"\x43\x01\0\0\0" + b"\x43\x01\0\0\0\x03" * 249
    rows = b"".join(binary.row(r) + binary.formula_cell(0, tokens) for r in range(cells))
    edits = {}
    with zipfile.ZipFile(source) as archive:
        for info in archive.infolist():
            data = archive.read(info.filename)
            if info.filename == "xl/workbook.bin":
                out = b""
                for kind, body in binary.records(data):
                    if kind == binary.NAME:
                        (count,) = struct.unpack_from("<I", body, 9)
                        body = body[:9] + binary.wide("n" * 200) + body[13 + 2 * count :]
                    out += binary.record(kind, body)
                data = out
            elif re.fullmatch(r"xl/worksheets/sheet\d+\.bin", info.filename):
                records = list(binary.records(data))
                kinds = [kind for kind, _ in records]
                first, last = kinds.index(binary.BEGIN_CELLS), kinds.index(binary.END_CELLS)
                head, tail = records[: first + 1], records[last:]
                data = b"".join(binary.record(*r) for r in head) + rows
                data += b"".join(binary.record(*r) for r in tail)
            edits[info.filename] = data
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as new:
        for name, data in edits.items():
            new.writestr(name, data)
    return target


def _read_all(path, **limits):
    limited = dataclasses.replace(ReadLimits.UNTRUSTED, **limits)
    with sheetmosaic.open(path, limits=limited) as book:
        return [book.sheet(name) for name in book.sheet_names]


def test_what_a_binary_part_becomes_counts_against_the_limits(twins, tmp_path):
    """Its size in the archive is a thirtieth of what it is read as (ARCHITECTURE.md §5.5)."""
    path = _long_formulas(twins, tmp_path / "long.xlsb", 60)
    with zipfile.ZipFile(path) as archive:
        sizes = [info.file_size for info in archive.infolist()]
    assert max(sizes) < 100_000
    assert sum(sizes) < 250_000
    assert len(_read_all(path)) == 2
    with pytest.raises(LimitError, match="more than 1000000 bytes"):
        _read_all(path, max_part_bytes=1_000_000)
    with pytest.raises(LimitError, match="more than 5000000 bytes in all"):
        _read_all(path, max_total_bytes=5_000_000)  # one sheet's 3 MB is within it, two are not


def _zip(path, entries):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries:
            archive.writestr(name, data)
    return path


def test_the_package_is_checked_as_an_xlsx_files_is(twins, tmp_path):
    with zipfile.ZipFile(_twin(twins, "drawings")) as archive:
        entries = [(info.filename, archive.read(info.filename)) for info in archive.infolist()]
    path = tmp_path / "book.xlsb"
    with pytest.warns(UserWarning, match="Duplicate"):
        _zip(path, [*entries, ("xl/workbook.bin", b"")])
    with pytest.raises(PackageError, match="names this part twice"):
        sheetmosaic.read(path)
    drawing = next(name for name, _ in entries if name.startswith("xl/drawings/drawing"))
    dtd = b'<!DOCTYPE a [<!ENTITY b "c">]>'
    _zip(path, [(n, dtd + d if n == drawing else d) for n, d in entries])
    with pytest.raises(PackageError, match="declares a DTD"):
        sheetmosaic.read(path)
    _zip(path, entries)
    with pytest.raises(LimitError, match="parts, more than the limit of 3"):
        sheetmosaic.read(path, limits=ReadLimits(max_parts=3))
    data = bytearray(path.read_bytes())
    at = data.rindex(b"PK\x01\x02")  # the last entry of the directory: its flags say encrypted
    data[at + 8] |= 1
    path.write_bytes(data)
    with pytest.raises(PackageError, match="encrypted"):
        sheetmosaic.read(path)


def test_a_damaged_part_is_refused_without_the_files_folder(twins, tmp_path):
    source, part = _twin(twins, "cells"), "xl/worksheets/sheet1.bin"
    with zipfile.ZipFile(source) as archive:
        data = archive.read(part)
    path = binary.with_part(source, tmp_path / "book.xlsb", part, [data[:-7]])
    with pytest.raises(PackageError) as refused, sheetmosaic.open(path) as book:
        book.sheet(book.sheet_names[0])
    assert str(tmp_path) not in str(refused.value)


def test_the_command_and_the_server_take_binary_workbooks(twins, tmp_path, capsys):
    from sheetmosaic._serve import make_server, workbooks
    from sheetmosaic.cli import main

    path = tmp_path / "Book.XLSB"
    path.write_bytes(_twin(twins, "sheets").read_bytes())
    assert main(["view", str(path), "--list"]) == 0
    assert "O'Neil" in capsys.readouterr().out
    assert main(["view", str(path), "-t", "csv", "--notices", "none"]) == 0
    (tmp_path / "old.xls").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")
    assert [p.name for p in workbooks(tmp_path)] == ["Book.XLSB"]
    make_server(tmp_path, port=0).server_close()
    assert main(["view", str(tmp_path / "old.xls")]) == 1
    assert "does not read the old .xls format" in capsys.readouterr().err
