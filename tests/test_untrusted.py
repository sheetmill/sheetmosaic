"""``ReadLimits.UNTRUSTED``: the opt-in limits for files from people one does not trust (§5.5)."""

import dataclasses
import inspect
import re

import openpyxl
import pytest
from openpyxl.comments import Comment
from openpyxl.styles import Border, Side

import sheetmosaic
from sheetmosaic import LimitError, ReadLimits, _serve, cli
from tests.watchdog import GIB, bounded
from tests.workbooks import SHEET1, replace_sheet_data, rewrite, save

SHEET_RELS = "xl/worksheets/_rels/sheet1.xml.rels"


def test_the_preset_holds_what_serve_read_with_and_more_vml():
    assert (
        ReadLimits(
            max_parts=10_000,
            max_part_bytes=256 << 20,
            max_total_bytes=1 << 30,
            max_cells=1_048_576,
            max_vml_bytes=8 << 20,
        )
        == ReadLimits.UNTRUSTED
    )


def test_the_defaults_do_not_change():
    assert ReadLimits() == ReadLimits(100_000, 4 << 30, 16 << 30, 100_000_000, 1 << 30)
    assert ReadLimits() != ReadLimits.UNTRUSTED


def test_serve_reads_with_the_preset():
    default = inspect.signature(_serve.make_server).parameters["limits"].default
    assert default is ReadLimits.UNTRUSTED
    args = cli._parser().parse_args(["serve", "."])
    assert cli._limits(args) == ReadLimits.UNTRUSTED
    view = cli._parser().parse_args(["view", "book.xlsx"])
    assert cli._limits(view) == ReadLimits()


def _far_corner(path):
    """Values in A1:J20, and bordered empty cells down column A to row 65,514 and across that
    row to column IS: cells that draw, so the used range is 16.6 million cells."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].border = Border(bottom=Side("thin"))
    save(wb, path)
    values = "".join(
        f'<row r="{r}">' + "".join(f'<c r="{c}{r}"><v>{r}</v></c>' for c in "ABCDEFGHIJ") + "</row>"
        for r in range(1, 21)
    )
    edge = "".join(f'<row r="{r}"><c r="A{r}" s="1"/></row>' for r in range(21, 65514))
    last = "".join(
        f'<c r="{openpyxl.utils.get_column_letter(c)}65514" s="1"/>' for c in range(1, 254)
    )
    body = f'<sheetData>{values}{edge}<row r="65514">{last}</row></sheetData>'
    rewrite(path, SHEET1, replace_sheet_data(body))


@bounded(limit=GIB)
def test_the_preset_refuses_a_far_corner_that_draws_before_laying_it_out(tmp_path):
    path = tmp_path / "far.xlsx"
    _far_corner(path)
    with pytest.raises(LimitError, match="A1:IS65514 is 16575042 cells"):
        sheetmosaic.read(path, limits=ReadLimits.UNTRUSTED)
    with pytest.raises(LimitError):
        sheetmosaic.notices(path, "html", limits=ReadLimits.UNTRUSTED)


def _noted(path, *, comments=True):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active["A1"].comment = Comment("a note " * 20, "author")
    wb.save(path)
    if not comments:  # the VML drawing alone, as a sheet of form controls has it
        rewrite(
            path, SHEET_RELS, lambda xml: re.sub(r"<Relationship [^>]*/comments\"[^>]*/>", "", xml)
        )
    return path


@pytest.mark.parametrize("comments", [True, False], ids=["notes", "vml only"])
def test_a_vml_part_over_the_limit_is_refused(tmp_path, comments):
    path = _noted(tmp_path / "noted.xlsx", comments=comments)
    small = dataclasses.replace(ReadLimits.UNTRUSTED, max_vml_bytes=200)
    with pytest.raises(LimitError, match="bytes of VML"):
        sheetmosaic.read(path, limits=small)
    sheetmosaic.read(path, limits=ReadLimits.UNTRUSTED)  # well under 8 MiB


def test_the_vml_limit_is_an_option_of_both_commands(tmp_path):
    path = _noted(tmp_path / "noted.xlsx")
    args = cli._parser().parse_args(["view", str(path), "--max-vml-bytes", "200"])
    assert cli._limits(args).max_vml_bytes == 200
