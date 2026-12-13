"""Shapes on the drawing layer (§4.22): read, placed with the pictures in one z-order, drawn in
HTML; what is not drawn so far is reported."""

import pytest

import sheetmosaic
from tests.workbooks import rewrite

openpyxl = pytest.importorskip("openpyxl")

from capture.drawing import Group, Pic, Shape, add_pictures, png  # noqa: E402

RED, BLUE = (255, 0, 0), (0, 0, 255)


def _book(tmp_path, *objects, cells="A1:F8"):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active[cells.split(":")[1]] = "y"
    path = tmp_path / f"shapes{len(list(tmp_path.iterdir()))}.xlsx"
    wb.save(path)
    add_pictures(path, list(objects))
    return path


def _codes(rendered, backend="html"):
    return {n.code for n in sheetmosaic.notices(rendered, backend)}


def test_shapes_and_pictures_take_one_z_order(tmp_path):
    path = _book(
        tmp_path,
        Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00", name="under"),
        Pic("twoCell", (2, 0, 2, 0), (4, 0, 4, 0), image=png(4, 4, (RED,)), name="middle"),
        Shape("twoCell", (3, 0, 3, 0), (5, 0, 5, 0), fill="0000FF", name="over"),
    )
    sheet = sheetmosaic.read(path)
    assert [s.name for s in sheet.shapes] == ["under 1", "over 3"]
    assert [s.geometry for s in sheet.shapes] == ["rect", "rect"]
    rendered = sheet.layout("excel")
    kinds = [type(d).__name__ for d in rendered.objects]
    assert kinds == ["ShapeDraw", "PictureDraw", "ShapeDraw"]
    assert [d.shape.name for d in rendered.shapes] == ["under 1", "over 3"]
    page = sheetmosaic.render(rendered, "html")
    assert page.index("background:#00FF00") < page.index('class="sm-picture"')
    assert page.index('class="sm-picture"') < page.index("background:#0000FF")
    assert "shape" not in _codes(rendered)
    assert "drawing.shape" not in {n.code for n in sheet.notices}


def test_a_group_member_is_drawn_turned_with_its_group(tmp_path):
    space = (0, 0, 1_000_000, 1_000_000)
    member = Shape(fill="FF0000", frame=(0, 0, 500_000, 1_000_000), name="left")
    path = _book(
        tmp_path,
        Group("twoCell", (1, 0, 1, 0), (5, 0, 4, 0), members=(member,), frame=space,
              child=space, rotation=90),
    )  # fmt: skip
    [draw] = sheetmosaic.read(path).layout("excel").shapes
    # the group's box, B2 to E4 (192 by 45 pt), filled by its turned frame: the left half is the
    # top half (captured on both platforms, drawing_layers)
    assert (draw.left, draw.top, draw.width, draw.height) == (48.0, 15.0, 192.0, 22.5)
    assert (draw.rotation, draw.flip_h, draw.flip_v) == (90.0, False, False)
    page = sheetmosaic.render(sheetmosaic.read(path).layout("excel"), "html")
    assert "transform:rotate(90deg);background:#FF0000" in page


def test_a_shape_not_drawn_so_far_is_reported(tmp_path):
    path = _book(tmp_path, Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00"))
    rewrite(
        path,
        "xl/drawings/drawing1.xml",
        lambda t: t.replace(
            "<a:noFill /></a:ln>", '<a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
        ),
    )
    sheet = sheetmosaic.read(path)
    assert "drawing.shape" in {n.code for n in sheet.notices}
    [shape] = sheet.shapes
    assert not shape._drawn
    assert sheet.layout("excel").objects == ()


def test_outputs_that_draw_no_shapes_report_them(tmp_path):
    path = _book(tmp_path, Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00"))
    rendered = sheetmosaic.read(path).layout("characters")
    assert "shape" in _codes(rendered, "text")


def test_a_shape_past_a_given_range_is_cut_or_left_out(tmp_path):
    path = _book(
        tmp_path,
        Shape("twoCell", (1, 0, 1, 0), (4, 0, 4, 0), fill="00FF00", name="cut"),
        Shape("twoCell", (6, 0, 6, 0), (7, 0, 7, 0), fill="0000FF", name="outside"),
    )
    rendered = sheetmosaic.read(path, ref="A1:C3").layout("excel")
    codes = {n.code: n.count for n in rendered.notices}
    assert (codes["shape.cut"], codes["shape.outside"]) == (1, 1)
    assert [d.shape.name for d in rendered.shapes] == ["cut 1"]
