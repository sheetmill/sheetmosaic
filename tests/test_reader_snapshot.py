"""``tools/reader_snapshot.py``: digests of what values are, and the sweep's chunks."""

import dataclasses
import json
import sys
from pathlib import Path

import pytest
import xlformat

import sheetmosaic

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
import reader_snapshot  # noqa: E402


def test_an_error_is_digested_by_its_pair():
    value = reader_snapshot._value
    assert value(xlformat.ExcelError("#CALC!", 15)) == ("error", "#CALC!", 15)
    assert value(xlformat.ExcelError("#CALC!")) != value(xlformat.ExcelError("#CALC!", 15))
    assert value(xlformat.ExcelError.NA) != value("#N/A")
    assert value(xlformat.ExcelError("#NEWCODE!")) == ("error", "#NEWCODE!", None)
    # every other value as Python prints it, so earlier snapshots of them stay comparable
    assert [value(v) for v in (None, True, 3, 0.5, "x")] == ["None", "True", "3", "0.5", "'x'"]


def _book(tmp_path):
    """A workbook with an error, rich text, a link, a merge, an outline and a filter."""
    openpyxl = pytest.importorskip("openpyxl")
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    from tests.workbooks import rewrite, save

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = CellRichText("plain ", TextBlock(InlineFont(b=True, color="FF0000"), "bold"))
    ws["B1"] = "=1/0"
    ws["C1"] = 45000.5
    ws["C1"].number_format = "yyyy-mm-dd hh:mm"
    ws["D1"] = "link"
    ws["D1"].hyperlink = "https://example.com/"
    ws.merge_cells("A3:B3")
    ws.row_dimensions[4].outline_level = 1
    ws.auto_filter.ref = "A1:D2"
    path = save(wb, tmp_path / "book.xlsx")
    return rewrite(path, "xl/worksheets/sheet1.xml", lambda x: x.replace(
        "<f>1/0</f><v></v>", "<f>1/0</f><v>#DIV/0!</v>").replace(
        '<c r="B1"><f>1/0</f>', '<c r="B1" t="e"><f>1/0</f>'))  # fmt: skip


def _walk(item, found):
    found.add(type(item))
    if dataclasses.is_dataclass(item) and not isinstance(item, type):
        for field in dataclasses.fields(item):
            _walk(getattr(item, field.name), found)
    elif isinstance(item, (tuple, list, set, frozenset)):
        for part in item:
            _walk(part, found)
    elif isinstance(item, dict):
        for key, part in item.items():
            _walk(key, found)
            _walk(part, found)


def test_a_digested_item_holds_only_builtins_sheetmosaic_types_and_errors(tmp_path):
    # A provider type other than an error (digested by its pair) would print as its provider
    # prints it, so a change of that print would move the digest.
    sheet = sheetmosaic.read(_book(tmp_path), platform="mac", recalc_on_load="off")
    assert sheet.cell(1, 2).kind == "error"
    assert sheet.cell(1, 1).runs
    found: set[type] = set()
    for row in sheet.cells:
        for cell in row:
            for item in (cell.value, cell.style, cell.runs, cell.hyperlink):
                _walk(item, found)
    items = (sheet.view, sheet.outline, sheet.merges, sheet.print_areas, sheet.normal_font)
    for item in (*sheet.rows, *sheet.columns, *items, sheet.grid_color, sheet.autofilters):
        _walk(item, found)
    foreign = {
        t
        for t in found
        if t.__module__ != "builtins" and not t.__module__.startswith("sheetmosaic")
    }
    assert foreign == {xlformat.ExcelError}


def test_a_change_in_how_an_error_prints_moves_no_digest(tmp_path, monkeypatch):
    path = _book(tmp_path)
    with sheetmosaic.open(path, platform="mac", recalc_on_load="off") as book:
        before = reader_snapshot._sheet(book, "Sheet")
    monkeypatch.setattr(xlformat.ExcelError, "__repr__", lambda self: "printed otherwise")
    with sheetmosaic.open(path, platform="mac", recalc_on_load="off") as book:
        after = reader_snapshot._sheet(book, "Sheet")
    assert before == after


def test_pages_hold_the_text_by_count_and_the_text_view_has_fields_of_its_own(tmp_path, capsys):
    openpyxl = pytest.importorskip("openpyxl")
    from sheetmosaic import _layout

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = 1234567, 0.5
    ws["A1"].number_format, ws["A2"].number_format = "#,##0", "_(* #,##0.0_)"
    ws.column_dimensions["A"].width = 9.140625  # nine characters, in a column of eight digits
    path = tmp_path / "text.xlsx"
    wb.save(path)
    sheet = sheetmosaic.read(path)
    own = _layout._as_excel
    found = reader_snapshot._rendered(sheet)
    assert _layout._as_excel is own
    html = sheetmosaic.render(sheet, "html", on_notice="ignore")
    text = sheetmosaic.render(sheet, "text", on_notice="ignore")
    with reader_snapshot._counting():
        counted = sheetmosaic.render(sheet, "text", on_notice="ignore")
    assert ("1,234,567" in text, "########" in counted) == (True, True)
    assert found["pages"] == reader_snapshot._digest([html, counted])
    assert found["text"] == reader_snapshot._digest([text])
    assert found["text_view"] == [2, 0, 1, 1]
    # a value the two layouts show otherwise is counted, and diff names its sheet
    excel = sheet.layout("excel")
    with reader_snapshot._counting():
        view = reader_snapshot._text_view(excel, sheet.layout("characters"), {})
    assert view[:2] == [2, 1]
    reader_snapshot._print_text_view({("a/text.xlsx", "Sheet", False): {"text_view": view}})
    assert "1 unlike the excel layout's" in capsys.readouterr().out


def test_a_sweep_joins_its_chunks_in_the_lists_order(tmp_path, monkeypatch):
    # Three workbooks in chunks of one file, two at a time, each chunk under the watchdog.
    monkeypatch.setenv("PYTHONPATH", "")  # the sweep sets it for its children; restored after
    paths = []
    for k in range(3):
        (tmp_path / str(k)).mkdir()
        paths.append(str(_book(tmp_path / str(k))))
    listing = tmp_path / "list.txt"
    listing.write_text("\n".join(paths) + "\n")
    out = tmp_path / "out.jsonl"
    reader_snapshot.sweep(str(ROOT / "src"), str(listing), str(out), workers=2, chunk=1)
    files = [json.loads(line)["file"] for line in out.read_text().splitlines()]
    assert [f for i, f in enumerate(files) if i == 0 or f != files[i - 1]] == paths
    assert not list(tmp_path.glob("out.jsonl.*"))
    # each chunk's peak, as the watchdog read it: here a chunk is one workbook
    peaks = [line.split("\t") for line in (tmp_path / "out.peaks.tsv").read_text().splitlines()]
    assert sorted(row[3] for row in peaks) == sorted(paths)
    assert all(int(row[0]) > 0 and row[2] == "1" and row[4] == "ok" for row in peaks)


def test_a_sweep_in_the_times_order_writes_the_same_records(tmp_path, monkeypatch):
    # The times put the list's last workbook first and leave one untimed: the records come out
    # at their places in the list all the same, and the sweep's times follow the list.
    monkeypatch.setenv("PYTHONPATH", "")
    paths = []
    for k in range(4):
        (tmp_path / str(k)).mkdir()
        paths.append(str(_book(tmp_path / str(k))))
    paths.insert(2, str(tmp_path / "missing.xlsx"))  # a refusal: one record, an error
    listing = tmp_path / "list.txt"
    listing.write_text("\n".join(paths) + "\n")
    plain, ordered = tmp_path / "plain.jsonl", tmp_path / "ordered.jsonl"
    reader_snapshot.sweep(str(ROOT / "src"), str(listing), str(plain), workers=2, chunk=2)
    order = tmp_path / "order.tsv"
    order.write_text("".join(f"{k}\t{p}\n" for k, p in enumerate(paths[:4], start=1)))
    reader_snapshot.sweep(
        str(ROOT / "src"), str(listing), str(ordered), workers=2, chunk=2, order=str(order),
        budget=2.5,
    )  # fmt: skip
    assert ordered.read_bytes() == plain.read_bytes()
    times = (tmp_path / "ordered.times.tsv").read_text().splitlines()
    assert [line.split("\t")[1] for line in times] == paths
    assert not list(tmp_path.glob("ordered.jsonl.*"))


def test_the_slowest_workbooks_go_first_and_one_past_the_budget_alone():
    paths = [f"{name}.xlsx" for name in "abcdefg"]
    times = {"a.xlsx": 1.0, "b.xlsx": 30.0, "c.xlsx": 2.0, "d.xlsx": 5.0, "e.xlsx": 4.0}
    chunks = reader_snapshot._packed(paths, times, chunk=2, budget=10.0)
    # b alone (past the budget); d and e (9 s); c and a; then f and g, untimed, in the list's order
    assert chunks == [[1], [3, 4], [2, 0], [5, 6]]


def test_holding_the_clock_still_computes_today_on_the_fixed_day(tmp_path):
    # In a child: the pin patches xlrecalc's modules and sheetmosaic's clock for the process. The
    # clock sheetmosaic gives xlrecalc's Loader must pass its check under the pin, or every
    # workbook is refused and reported value.not_computed.
    import subprocess

    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=TODAY()"
    wb.save(tmp_path / "today.xlsx")
    script = (
        "import sys; sys.path.insert(0, sys.argv[1]); import reader_snapshot, sheetmosaic;"
        "reader_snapshot._hold_still(); s = sheetmosaic.read(sys.argv[2]);"
        "print(s.cell(1, 1).value, [n.code for n in s.notices])"
    )
    found = subprocess.run(
        [sys.executable, "-c", script, str(ROOT / "tools"), str(tmp_path / "today.xlsx")],
        capture_output=True, text=True, check=True,
    ).stdout.split(maxsplit=1)  # fmt: skip
    assert found == ["46023", "[]\n"]  # 2026-01-01, reader_snapshot.FIXED_NOW's day


def test_a_crash_is_counted_unless_known_and_a_refusal_is_a_result(tmp_path, capsys):
    records = [
        {"file": "/c/a.xlsx", "sheet": "S", "layout_error": "layout excel: IndexError: (4, 2)"},
        {"file": "/c/a.xlsx", "sheet": "D", "error": "NotAWorksheetError: 'D' is a dialog sheet"},
        {"file": "/c/b.xlsx", "sheet": "T", "layout_error": "render html: LimitError: too many"},
        {"file": "/c/b.xlsx", "sheet": "U", "values": "x"},
    ]
    after = tmp_path / "after.jsonl"
    after.write_text("".join(json.dumps(r) + "\n" for r in records), encoding="utf-8")
    assert reader_snapshot.raises(str(after)) == 1
    printed = capsys.readouterr().out
    assert "layout_error IndexError 1" in printed
    assert "error NotAWorksheetError 1" in printed
    known = tmp_path / "known.txt"
    known.write_text(
        "# the crash fixed after the release\na.xlsx\tS\tIndexError\n", encoding="utf-8"
    )
    assert reader_snapshot.raises(str(after), str(known)) == 0


def test_a_field_one_snapshot_lacks_is_named_not_compared(tmp_path, capsys):
    old = {"file": "/c/a.xlsx", "sheet": "S", "values": "x"}
    new = {**old, "layout": "y", "pages": "z"}
    a, b = tmp_path / "a.jsonl", tmp_path / "b.jsonl"
    a.write_text(json.dumps(old) + "\n", encoding="utf-8")
    b.write_text(json.dumps(new) + "\n", encoding="utf-8")
    reader_snapshot.diff(str(a), str(b))
    printed = capsys.readouterr().out
    assert "fields only one side holds (not compared): layout in 1, pages in 1" in printed
    assert "\nlayout:" not in printed
