"""SmartArt diagrams drawn from the drawing Excel saves beside their data (§4.22), and shapes of
their own geometry (``a:custGeom``)."""

import shutil
import xml.etree.ElementTree as ET

import pytest

import sheetmosaic
from sheetmosaic._preset_geometry import custom, paths
from tests.workbooks import rewrite

pytest.importorskip("openpyxl")
from capture import smartart as suite

A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _copy(tmp_path):
    path = tmp_path / "smartart.xlsx"
    shutil.copyfile(suite.MADE, path)
    return path


def _codes(path):
    return {n.code for n in sheetmosaic.read(path, platform="windows").layout("excel").notices}


def _diagram_draws(path, platform="windows"):
    rendered = sheetmosaic.read(path, platform=platform).layout("excel")
    return [d for d in rendered.shapes if d.shape._diagram is not None]


def test_a_shape_of_its_own_geometry_is_evaluated_as_a_preset():
    element = ET.fromstring(
        f'<a:custGeom xmlns:a="{A}"><a:avLst/><a:gdLst/><a:pathLst>'
        '<a:path w="100" h="50"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
        '<a:lnTo><a:pt x="100" y="50"/></a:lnTo></a:path></a:pathLst></a:custGeom>'
    )
    found = custom(element)
    assert found is not None
    [drawn] = paths(found, 200.0, 100.0)
    assert drawn.path == (("move", (-100.0, -50.0)), ("line", (100.0, 50.0)))


def test_a_geometry_of_its_own_without_a_path_is_none():
    assert custom(ET.fromstring(f'<a:custGeom xmlns:a="{A}"><a:pathLst/></a:custGeom>')) is None


def test_every_shape_of_the_saved_drawings_is_drawn():
    draws = _diagram_draws(suite.MADE)
    assert len(draws) == sum(len(f.diagram.shapes) for _, f in suite.diagrams())
    # the org chart's connectors are lines of their own geometry
    assert sum(d.shape._custom is not None for d in draws) == 3


def test_a_color_offset_other_than_zero_is_reported(tmp_path):
    path = _copy(tmp_path)
    assert "drawing.shape" not in _codes(path)
    offset = ('<a:hueOff val="0" />', '<a:hueOff val="600000" />')
    rewrite(path, "xl/diagrams/drawing1.xml", lambda t: t.replace(*offset, 1))
    assert "drawing.shape" in _codes(path)


def test_a_diagram_without_its_saved_drawing_is_reported(tmp_path):
    path = _copy(tmp_path)
    assert "drawing.other" not in _codes(path)
    rewrite(path, "xl/diagrams/data1.xml", lambda t: t.replace('relId="rId', 'relId="none', 1))
    assert "drawing.other" in _codes(path)
    assert len(_diagram_draws(path)) == len(_diagram_draws(suite.MADE)) - 5  # the block list's


def test_text_lies_in_its_own_text_box():
    # a cycle's node: the text box is inside the circle, centered on it
    for draw in _diagram_draws(suite.MADE):
        if draw.shape._text_box is None or draw.text is None:
            continue
        tx, ty, tw, th = draw.shape._text_box
        sx, sy, sw, sh = draw.shape._diagram
        text = draw.text
        assert text.left + text.width / 2 == pytest.approx(tx + tw / 2 - (sx + sw / 2), abs=1e-6)
        assert text.top + text.height / 2 == pytest.approx(ty + th / 2 - (sy + sh / 2), abs=1e-6)


def test_a_path_without_its_own_size_is_in_the_shapes_units():
    # the org chart's connectors: points in EMU from the shape's corner, within its box
    from tests.test_suite_smartart import _points

    connectors = [d for d in _diagram_draws(suite.MADE) if d.shape._custom is not None]
    assert connectors
    for draw in connectors:
        xs, ys = zip(*_points(draw), strict=True)
        assert draw.left - 1e-6 <= min(xs)
        assert max(xs) <= draw.left + draw.width + 1e-6
        assert draw.top - 1e-6 <= min(ys)
        assert max(ys) <= draw.top + draw.height + 1e-6
