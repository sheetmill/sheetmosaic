"""Pictures (``Sheet.pictures``, ``Book.image``, ARCHITECTURE.md §4.22)."""

import base64
import re
import struct

import pytest
import xlio

import sheetmosaic
from sheetmosaic.backends import get_backend
from tests.workbooks import rewrite

openpyxl = pytest.importorskip("openpyxl")

from capture.drawing import EMU, Pic, add_pictures, png, svg  # noqa: E402

QUAD = png(80, 40)
BLUE = png(8, 8, ((0, 0, 255),))


@pytest.fixture
def book(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    path = tmp_path / "pictures.xlsx"
    wb.save(path)
    add_pictures(
        path,
        [
            Pic("twoCell", (2, 0, 3, 0), (4, 10 * EMU, 6, 0), image=QUAD, description="alt",
                crop=(25000, 0, 0, 50000), edit_as="oneCell"),
            Pic("oneCell", (1, 0, 1, 0), ext=(60 * EMU, 30 * EMU), image=BLUE, svg=svg(8, 8),
                rotation=90, flip_h=True, hidden=True),
            Pic("absolute", pos=(100 * EMU, 200 * EMU), ext=(40 * EMU, 20 * EMU),
                link="file:///nowhere.png"),
        ],
    )  # fmt: skip
    return path


def test_pictures_read_in_z_order_with_xlio_s_names(book):
    pictures = sheetmosaic.read(book).pictures
    assert [p.anchor.kind for p in pictures] == ["twoCell", "oneCell", "absolute"]
    first, second, third = pictures
    assert first.anchor.from_.column == 2
    assert first.anchor.to.row_offset == 0
    assert first.anchor.to.column_offset == 10 * EMU
    assert first.anchor.edit_as == "oneCell"
    assert (first.description, first.crop) == ("alt", (0.25, 0.0, 0.0, 0.5))
    assert (second.rotation, second.flip_h, second.hidden) == (90.0, True, True)
    assert second.anchor.ext == (60 * EMU, 30 * EMU)
    assert third.anchor.pos == (100 * EMU, 200 * EMU)
    assert (third.link_target, third.link_external) == ("file:///nowhere.png", True)


def test_read_reads_the_images_before_it_closes_the_file(book):
    first, second, third = sheetmosaic.read(book).pictures
    assert first.image.data == QUAD
    assert first.image.media_type == "image/png"
    assert second.image.svg == svg(8, 8)
    assert third.image is None  # linked only: never fetched


def test_a_book_reads_images_on_demand_while_it_is_open(book):
    with sheetmosaic.open(book) as opened:
        pictures = opened.sheet().pictures
        assert [p.image for p in pictures] == [None, None, None]
        assert opened.image(pictures[0]).data == QUAD
        assert opened.image(pictures[2]) is None
    with pytest.raises(ValueError, match="closed"):
        opened.image(pictures[1])


def test_a_sheet_without_a_drawing_has_no_pictures(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "plain.xlsx")
    assert sheetmosaic.read(tmp_path / "plain.xlsx").pictures == ()


def test_a_picture_anchored_outside_a_range_cutting_the_data_is_reported(book, tmp_path):
    path = tmp_path / "cut.xlsx"
    path.write_bytes(book.read_bytes())
    wb = openpyxl.load_workbook(path)
    wb.active["H12"] = "data past the pictures"  # the range A1:B2 now cuts through the data
    wb.save(tmp_path / "plain.xlsx")
    add_pictures(tmp_path / "plain.xlsx", [
        Pic("twoCell", (2, 0, 3, 0), (4, 10 * EMU, 6, 0), image=QUAD),
        Pic("absolute", pos=(100 * EMU, 200 * EMU), ext=(40 * EMU, 20 * EMU), image=QUAD),
    ])  # fmt: skip
    rendered = sheetmosaic.read(tmp_path / "plain.xlsx", ref="A1:B2").layout("excel")
    assert rendered.pictures == ()
    assert not any(r.added for r in rendered.rows)
    found = [n for n in rendered.notices if n.code == "picture.outside"]
    assert sum(n.count for n in found) == 2  # one notice a picture, named


# --- drawn in HTML (backends/html/_pictures.py)


def _html(sheet, **options):
    return sheetmosaic.render(
        sheet, sheetmosaic.backends.HTMLBackend(**options), on_notice="ignore"
    )


def _images(page):
    return re.findall(r'<img class="sm-picture" alt="([^"]*)" src="data:([^;]+);base64,([^"]+)" '
                      r'style="([^"]+)">', page)  # fmt: skip


def _codes(sheet, backend="html"):
    rendered = sheet.layout(get_backend(backend).mode)
    return {n.code: n for n in sheetmosaic.notices(rendered, get_backend(backend))}


def _retype(path, content_type):
    """Declare the workbook's PNG parts of another content type."""
    edit = lambda t: t.replace('ContentType="image/png"', f'ContentType="{content_type}"')  # noqa: E731
    rewrite(path, "[Content_Types].xml", edit)


def _book(tmp_path, *pictures, cells="A1:F8", freeze=None):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active[cells.split(":")[1]] = "y"
    wb.active.freeze_panes = freeze
    path = tmp_path / f"drawn{len(list(tmp_path.iterdir()))}.xlsx"
    wb.save(path)
    add_pictures(path, list(pictures))
    return path


def test_html_draws_a_picture_in_its_box_as_a_data_uri(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (3, 0, 4, 0), image=QUAD,
                               description='a "quad" <b>'))  # fmt: skip
    page = _html(sheetmosaic.read(path))
    [(alt, media_type, data, style)] = _images(page)
    assert alt == "a &quot;quad&quot; &lt;b&gt;"
    assert (media_type, base64.b64decode(data)) == ("image/png", QUAD)
    # B2 to D5 of default columns (48 pt, 64 px) and rows (15 pt, 20 px)
    assert style == "left:64px;top:20px;width:128px;height:60px"
    assert "picture" not in _codes(sheetmosaic.read(path))  # shown


def test_html_draws_the_svg_version_where_there_is_one(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=BLUE, svg=svg(8, 8)))
    [(_, media_type, data, _)] = _images(_html(sheetmosaic.read(path)))
    assert (media_type, base64.b64decode(data)) == ("image/svg+xml", svg(8, 8))


def test_html_takes_the_image_type_from_its_bytes(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))
    _retype(path, "image/jpeg")
    [(_, media_type, _, _)] = _images(_html(sheetmosaic.read(path)))
    assert media_type == "image/png"


def test_a_picture_html_cannot_draw_is_an_empty_box_and_reported(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=b"\x01\x00\x00\x00EMF"),
                 Pic("twoCell", end=(1, 0, 1, 0), link="file:///nowhere.png"))  # fmt: skip
    _retype(path, "image/x-emf")
    sheet = sheetmosaic.read(path)
    page = _html(sheet)
    assert _images(page) == []
    assert page.count('class="sm-picture sm-placeholder"') == 2
    found = _codes(sheet)
    assert (found["picture.format"].outcome, found["picture.linked"].reason) == (
        "omitted",
        "unsafe",
    )
    assert "never fetches" in found["picture.linked"].message


def test_an_emf_that_wraps_one_bitmap_is_drawn_as_that_bitmap(tmp_path):
    from capture.picture_metafile import EMF, Metafile, emf

    whole = Pic("twoCell", end=(1, 0, 1, 0), image=emf(Metafile()), content_type=EMF)
    corner = Pic("twoCell", end=(2, 0, 2, 0), image=emf(Metafile(dest=(0, 0, 20, 10))),
                 content_type=EMF)  # fmt: skip
    sheet = sheetmosaic.read(_book(tmp_path, whole, corner))
    page = _html(sheet)
    [(_, media_type, data, _)] = _images(page)  # the whole one, as a plain picture
    assert media_type == "image/png"
    assert base64.b64decode(data).startswith(b"\x89PNG")
    # the other in a frame: its bitmap the frame's top-left quarter (an outset of a whole image)
    image = re.search(r'<img class="sm-image" alt="" src="data:image/png;[^"]+" style="([^"]+)"',
                      page)  # fmt: skip
    assert image is not None
    assert image[1] == "left:0px;top:0px;width:64px;height:20px"  # half of 128 by 40 px
    assert "picture.format" not in _codes(sheet)
    draw = sheet.layout("excel").pictures[1]
    assert draw.crop == (0.0, 0.0, -1.0, -1.0)


def _vector(tmp_path):
    """A workbook of one EMF that is more than a bitmap (a rectangle drawn), 2 by 1 columns, and
    one that wraps a bitmap."""
    from capture.picture_metafile import EMF, Metafile, emf

    drawn = bytearray(emf(Metafile()))
    rect = struct.pack("<II4i", 43, 24, 0, 0, 4, 4)  # EMR_RECTANGLE before the end
    at = len(drawn) - 20
    drawn[at:at] = rect
    struct.pack_into("<I", drawn, 48, len(drawn))
    return _book(
        tmp_path,
        Pic("twoCell", end=(2, 0, 1, 0), image=bytes(drawn), content_type=EMF),
        Pic("twoCell", end=(1, 0, 1, 0), image=emf(Metafile()), content_type=EMF),
    )


def test_a_picture_converter_draws_what_a_browser_does_not(tmp_path):
    given = []

    def convert(picture):
        given.append(picture)
        return sheetmosaic.Image("image/png", QUAD)

    sheet = sheetmosaic.read(_vector(tmp_path), picture_converter=convert)
    draws = sheet.layout("excel").pictures
    assert [d.image is not None for d in draws] == [True, True]
    [picture] = given  # the wrapped bitmap is unwrapped, never given to the converter
    assert isinstance(picture, sheetmosaic.ConvertiblePicture)
    assert (picture.media_type, picture.width, picture.height) == ("image/x-emf", 96.0, 15.0)
    assert picture.part.startswith("xl/media/")
    assert picture.data[40:44] == b" EMF"
    assert draws[0].image.data == QUAD
    assert draws[0].crop is None
    found = _codes(sheet)
    assert found["picture.converted"].outcome == "approximated"
    assert "picture.format" not in found
    page = _html(sheet)
    assert len(_images(page)) == 2


def test_a_converter_is_called_once_an_image_part_a_book(tmp_path):
    calls = []
    with sheetmosaic.open(_vector(tmp_path), picture_converter=calls.append) as book:
        book.sheet().layout("excel")
        book.sheet().layout("excel")  # a sheet read again: the book's image already converted
    assert len(calls) == 1


@pytest.mark.parametrize(
    "converter",
    [
        lambda picture: 1 / 0,
        lambda picture: sheetmosaic.Image("image/png", b"not a png"),
        lambda picture: b"\x89PNG\r\n\x1a\n",  # bytes, not an Image
        lambda picture: sheetmosaic.Image("image/svg+xml", b"<html><script/></html>"),
    ],
)
def test_what_a_converter_raises_or_returns_amiss_keeps_the_box_and_is_reported(
    tmp_path, converter
):
    sheet = sheetmosaic.read(_vector(tmp_path), picture_converter=converter)
    assert sheet.layout("excel").pictures[0].image is None
    found = _codes(sheet)
    assert found["picture.converter_error"].outcome == "omitted"
    assert _html(sheet).count('class="sm-picture sm-placeholder"') == 1


def test_a_converter_that_gives_none_leaves_the_picture_reported_as_before(tmp_path):
    sheet = sheetmosaic.read(_vector(tmp_path), picture_converter=lambda picture: None)
    found = _codes(sheet)
    assert "picture.format" in found
    assert "picture.converter_error" not in found


def test_an_svg_from_a_converter_is_drawn_as_svg(tmp_path):
    convert = lambda picture: sheetmosaic.Image("image/svg+xml", svg(8, 8))  # noqa: E731
    sheet = sheetmosaic.read(_vector(tmp_path), picture_converter=convert)
    media = sorted(t for _, t, _, _ in _images(_html(sheet)))
    assert media == ["image/png", "image/svg+xml"]


def test_render_takes_a_converter_for_a_workbook_not_for_a_sheet(tmp_path):
    path = _vector(tmp_path)
    convert = lambda picture: sheetmosaic.Image("image/png", QUAD)  # noqa: E731
    page = sheetmosaic.render(path, "html", picture_converter=convert, on_notice="ignore")
    assert len(_images(page)) == 2
    with pytest.raises(ValueError, match="picture_converter= to read"):
        sheetmosaic.render(sheetmosaic.read(path), "html", picture_converter=convert)
    with pytest.raises(TypeError, match="picture_converter"):
        sheetmosaic.read(path, picture_converter="convert")


def test_notices_report_what_a_render_with_the_converter_reports(tmp_path):
    path = _vector(tmp_path)
    convert = lambda picture: sheetmosaic.Image("image/png", QUAD)  # noqa: E731
    found = []
    sheetmosaic.render(path, "html", picture_converter=convert, on_notice=found.append)
    previewed = sheetmosaic.notices(path, "html", picture_converter=convert)
    assert [n.code for n in previewed] == [n.code for n in found]
    assert "picture.converted" in {n.code for n in previewed}
    assert "picture.format" in {n.code for n in sheetmosaic.notices(path, "html")}


def test_a_picture_from_a_closed_book_is_an_empty_box_and_reported(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))
    with sheetmosaic.open(path) as opened:
        sheet = opened.sheet()
        assert len(_images(_html(sheet))) == 1  # read while the book is open
    page = _html(sheet)
    assert (_images(page), page.count("sm-placeholder")) == ([], 2)  # the class and the box
    assert _codes(sheet)["picture.unread"].outcome == "omitted"


def test_crop_rotation_and_flips_are_drawn_in_a_frame(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, crop=(25000, 0, 0, 0)),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, rotation=90, flip_h=True),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))  # fmt: skip
    sheet = sheetmosaic.read(path)
    assert "picture.transform" not in _codes(sheet)  # shown
    page = _html(sheet)
    frames = re.findall(r'<div class="sm-frame" style="([^"]+)"><img class="sm-image" alt="" '
                        r'src="data:image/png;base64,[^"]+" style="([^"]+)">', page)  # fmt: skip
    # A1 is 64 by 20 px: the crop moves the image a third of the frame left and widens it;
    # the turned frame is the box with its sides swapped, flipped and then turned
    assert frames == [
        ("left:0px;top:0px;width:64px;height:20px",
         "left:-21.33px;top:0px;width:85.33px;height:20px"),
        ("left:22px;top:-22px;width:20px;height:64px;transform:rotate(90deg) scale(-1,1)",
         "left:0px;top:0px;width:20px;height:64px"),
    ]  # fmt: skip
    assert len(_images(page)) == 1  # the plain one


def test_an_outline_is_reported_until_drawn(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, line=(EMU, "FF0000")),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))  # fmt: skip
    found = _codes(sheetmosaic.read(path))["picture.line"]
    assert (found.outcome, found.count) == ("approximated", 1)
    no_fill = path.parent / "no_fill.xlsx"
    no_fill.write_bytes(path.read_bytes())
    solid = r'<a:solidFill><a:srgbClr val="FF0000" ?/></a:solidFill>'  # either XML form
    rewrite(no_fill, "xl/drawings/drawing1.xml", lambda t: re.sub(solid, "<a:noFill/>", t))
    assert "picture.line" not in _codes(sheetmosaic.read(no_fill))


def test_outputs_that_draw_no_pictures_report_them_once(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, rotation=30,
                               line=(EMU, "FF0000")),
                 Pic("twoCell", end=(1, 0, 1, 0), link="file:///nowhere.png"),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, hidden=True))  # fmt: skip
    sheet = sheetmosaic.read(path)
    for backend in ("text", "rich", "markdown", "csv"):
        found = {c: n for c, n in _codes(sheet, backend).items() if c.startswith("picture")}
        assert list(found) == ["picture"], backend
        assert (found["picture"].outcome, found["picture"].count) == ("omitted", 2)


def test_a_picture_past_the_used_range_extends_it(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (5, 0, 4, 0), image=QUAD), cells="A1:C3")
    sheet = sheetmosaic.read(path)
    rendered = sheet.layout("excel")
    # B2 to E4, the cells it covers: columns D and E and row 4 are added, empty, at the
    # default sizes, as columns are for spilled text
    assert [(c.index, c.added) for c in rendered.columns] == [
        (1, False), (2, False), (3, False), (4, True), (5, True)]  # fmt: skip
    assert [(r.index, r.added) for r in rendered.rows] == [
        (1, False), (2, False), (3, False), (4, True)]  # fmt: skip
    assert rendered.rows[3].height_pt == 15.0
    assert all(c.cell.kind == "empty" for c in rendered.rows[3].cells)
    [draw] = rendered.pictures
    assert (draw.left, draw.top, draw.width, draw.height) == (48.0, 15.0, 192.0, 45.0)
    assert not [n for n in rendered.notices if n.code.startswith("picture")]
    page = _html(sheet)
    assert 'class="sm-pictures" style="left:0px;top:0px;width:320px;height:80px"' in page


def test_a_row_added_for_a_picture_past_a_hidden_column_is_laid_out(tmp_path):
    # Fitting a row added past the range read its hidden columns' cells, which the sheet does
    # not hold: an IndexError on 46 sheets of the corpus.
    path = _book(tmp_path, Pic("twoCell", (0, 0, 1, 0), (2, 0, 6, 0), image=QUAD), cells="A1:C3")
    hidden = '<cols><col min="2" max="2" hidden="1" width="9" customWidth="1" /></cols>'
    rewrite(
        path,
        "xl/worksheets/sheet1.xml",
        lambda text: text.replace("<sheetData", hidden + "<sheetData", 1),
    )
    rendered = sheetmosaic.read(path).layout("excel")
    assert [(r.index, r.added) for r in rendered.rows][3:] == [
        (4, True), (5, True), (6, True)]  # fmt: skip
    assert [r.height_pt for r in rendered.rows[3:]] == [15.0, 15.0, 15.0]


def test_a_given_range_cutting_the_data_cuts_the_picture(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (5, 0, 3, 0), image=QUAD), cells="A1:F8")
    rendered = sheetmosaic.read(path, ref="A1:C3").layout("excel")
    assert not any(c.added for c in rendered.columns)
    assert not any(r.added for r in rendered.rows)
    [draw] = rendered.pictures
    # B2 to F4: D to F lie past the range at the default width, cut at its edge
    assert (draw.left, draw.top, draw.width, draw.height) == (48.0, 15.0, 192.0, 30.0)
    assert [n.code for n in rendered.notices] == ["picture.cut"]
    page = _html(sheetmosaic.read(path, ref="A1:C3"))
    assert 'class="sm-pictures" style="left:0px;top:0px;width:192px;height:60px"' in page


def test_a_picture_too_far_from_the_data_is_cut_not_reached(tmp_path):
    # Reaching row 100,000 would add 5 by 99,997 empty cells: past PICTURE_CELLS
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (2, 0, 99_999, 0), image=QUAD),
                 cells="A1:E3")  # fmt: skip
    rendered = sheetmosaic.read(path).layout("excel")
    assert len(rendered.rows) == 3
    assert [n.code for n in rendered.notices] == ["picture.cut"]


def test_a_picture_starting_before_the_range_is_cut_at_its_edge(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (0, 0, 0, 0), (3, 0, 3, 0), image=QUAD))
    rendered = sheetmosaic.read(path, ref="B2:F8").layout("excel")
    [draw] = rendered.pictures
    assert (draw.left, draw.top, draw.width, draw.height) == (-48.0, -15.0, 144.0, 45.0)
    assert [n.code for n in rendered.notices] == ["picture.cut"]


def test_a_frozen_pane_draws_the_pictures_that_start_in_it(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD),
                 Pic("twoCell", (3, 0, 4, 0), (4, 0, 5, 0), image=BLUE), freeze="C3")  # fmt: skip
    page = _html(sheetmosaic.read(path))
    # the scrolling page draws both; each of the three panes' copies draws the first only
    assert len(_images(page)) == 2 + 3


def test_the_uri_states_a_type_of_sheetmosaic_s_never_the_file_s():
    # kind() already leaves a type a browser does not draw to a placeholder; this is the second
    # line: an image whose own media type is not one of ours gives no URI.
    from sheetmosaic._picture_model import Image, Picture, PictureDraw
    from sheetmosaic.backends.html._pictures import _source

    anchor = xlio.Anchor("twoCell", xlio.Marker(0, 0, 0, 0), xlio.Marker(1, 0, 1, 0))
    for media_type, expected in (('image/png" onerror="x', None), ("image/JPG", "image/jpeg")):
        image = Image(media_type, b"no magic")
        draw = PictureDraw(Picture(anchor, content_type="image/png", image=image), 0, 0, 1, 1)
        found = _source(draw)
        assert (found and found.split(";")[0].removeprefix("data:")) == expected


def test_a_workbook_that_hides_objects_shows_none_on_the_mac_only(tmp_path):
    # Under showObjects="none" Excel for Mac draws no object, Excel for Windows every object, as
    # under "all" (captures drawing_layers and windows/drawing_layers).
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))
    hide = '<workbookPr showObjects="none"'
    rewrite(path, "xl/workbook.xml", lambda t: re.sub(r"<workbookPr\b", hide, t, count=1))
    mac = sheetmosaic.read(path, platform="mac")
    assert mac.pictures == ()
    assert not any(c.startswith("picture") for c in _codes(mac, "text"))
    windows = sheetmosaic.read(path, platform="windows")
    assert len(windows.pictures) == 1
    assert len(windows.layout("excel").pictures) == 1


def test_html_draws_a_picture_at_its_zoom(tmp_path):
    # Excel scales a picture with the sheet's zoom (captures picture_zoom and its Windows twin)
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (3, 0, 4, 0), image=QUAD))
    [(_, _, _, style)] = _images(_html(sheetmosaic.read(path), zoom=200))
    assert style == "left:128px;top:40px;width:256px;height:120px"


def test_rows_added_for_a_picture_draw_with_every_feature_of_the_page(tmp_path):
    from openpyxl.formatting.rule import DataBarRule
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["name", "count", "twice"])  # a table's headings are text
    for row in range(2, 5):
        ws.append([f"h{row}", row, row * 2])
    thick = Side("thick")
    ws["C4"].border = Border(bottom=thick, right=thick)
    ws.add_table(Table(displayName="T", ref="A1:C3"))
    ws.conditional_formatting.add("B2:B4", DataBarRule("min", None, "max", None, "FF638EC6"))
    ws.row_dimensions.group(2, 3, outline_level=1)
    ws.freeze_panes = "B2"
    path = tmp_path / "features.xlsx"
    wb.save(path)
    add_pictures(path, [Pic("twoCell", (1, 0, 2, 0), (5, 0, 7, 0), image=QUAD)])
    sheet = sheetmosaic.read(path)
    rendered = sheet.layout("excel")
    assert [r.index for r in rendered.rows if r.added] == [5, 6, 7]
    assert [c.index for c in rendered.columns if c.added] == [4, 5]
    for options in ({}, {"column_headings": True, "row_headings": True}, {"freeze": "static"}):
        page = _html(sheet, **options)
        assert len(_images(page)) >= 1, options
    for name in ("text", "rich", "markdown", "csv"):
        pytest.importorskip("rich") if name == "rich" else None
        sheetmosaic.render(sheet, name, on_notice="ignore")


def _objects_only(tmp_path, *objects, sizes=None):
    wb = openpyxl.Workbook()
    if sizes is not None:
        sizes(wb.active)
    path = tmp_path / f"objects{len(list(tmp_path.iterdir()))}.xlsx"
    wb.save(path)
    add_pictures(path, list(objects))
    return path


def test_a_sheet_of_no_value_lays_out_the_cells_its_objects_reach(tmp_path):
    from capture.drawing import Shape

    def sizes(ws):
        ws.column_dimensions["E"].width = 20
        ws.column_dimensions["F"].hidden = True

    path = _objects_only(
        tmp_path,
        Pic("twoCell", (3, 0, 3, 0), (5, 0, 5, 0), image=png(4, 4)),
        Shape("twoCell", (6, 0, 6, 0), (8, 0, 8, 0), fill="00FF00"),
        sizes=sizes,
    )
    sheet = sheetmosaic.read(path)
    assert sheet.ref is None  # the read model is unchanged: no value
    rendered = sheet.layout("excel")
    # D4 to H9: the file's widths (E 20 characters), the hidden F left out, every row added
    assert [(c.index, c.width_pt) for c in rendered.columns] == [
        (4, 48.0), (5, 105.0), (7, 48.0), (8, 48.0),
    ]  # fmt: skip
    assert [r.index for r in rendered.rows] == [4, 5, 6, 7, 8]
    assert all(r.added for r in rendered.rows)
    picture, shape = rendered.objects
    assert (picture.left, picture.top, picture.width, picture.height) == (0.0, 0.0, 153.0, 30.0)
    assert (shape.left, shape.top) == (153.0, 45.0)
    assert "sm-picture" in sheetmosaic.render(rendered, "html")


def test_an_absolute_object_on_a_sheet_of_no_value_starts_the_range_at_a1(tmp_path):
    path = _objects_only(
        tmp_path,
        Pic("absolute", pos=(100 * EMU, 20 * EMU), ext=(40 * EMU, 20 * EMU), image=png(4, 4)),
    )
    rendered = sheetmosaic.read(path).layout("excel")
    assert (rendered.columns[0].index, rendered.rows[0].index) == (1, 1)
    [draw] = rendered.pictures
    assert (draw.left, draw.top, draw.width, draw.height) == (100.0, 20.0, 40.0, 20.0)


def test_objects_on_a_sheet_of_no_value_past_the_bound_are_reported(tmp_path):
    path = _objects_only(tmp_path, Pic("twoCell", (0, 0, 0, 0), (300, 0, 900, 0), image=png(4, 4)))
    rendered = sheetmosaic.read(path).layout("excel")
    assert rendered.rows == ()
    assert {n.code: n.count for n in rendered.notices}["picture.outside"] == 1


def test_columns_and_rows_added_past_the_values_take_the_files_sizes(tmp_path):
    def sizes(ws):
        ws["A1"] = 1
        ws.column_dimensions["C"].width = 30
        ws.row_dimensions[3].height = 40
        ws.column_dimensions["D"].hidden = True

    path = _objects_only(
        tmp_path, Pic("twoCell", (2, 0, 2, 0), (5, 0, 5, 0), image=png(4, 4)), sizes=sizes
    )
    rendered = sheetmosaic.read(path).layout("excel")
    assert [(c.index, c.width_pt) for c in rendered.columns] == [
        (1, 48.0), (2, 48.0), (3, 157.5), (5, 48.0),
    ]  # fmt: skip
    assert [(r.index, r.height_pt) for r in rendered.rows][2] == (3, 39.75)
    [draw] = rendered.pictures
    # C3 to F6's corner: 157.5 + 0 (D hidden) + 48, 39.75 + 15 + 15
    assert (draw.left, draw.top, draw.width, draw.height) == (96.0, 30.0, 205.5, 69.75)


def test_spilled_text_spills_into_columns_of_the_files_widths(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "a text long enough to spill past its own column"
    wb.active.column_dimensions["B"].width = 30
    path = tmp_path / "spill.xlsx"
    wb.save(path)
    rendered = sheetmosaic.read(path).layout("excel")
    assert [(c.index, c.width_pt) for c in rendered.columns][:2] == [(1, 48.0), (2, 157.5)]
