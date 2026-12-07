"""A conditional format's layer over a cell's style (``_dxf.overlay``, §4.21)."""

from sheetmosaic import Borders, CellStyle, DifferentialFormat, Font, Side
from sheetmosaic._dxf import overlay
from sheetmosaic._fill_border_model import Pattern

OWN = CellStyle(
    "0.00",
    Font("Calibri", 11.0, bold=True, italic=True, color="FF0000", theme_color=None),
    borders=Borders(left=Side("thick", "000000"), bottom=Side("thick", "000000")),
)


def test_a_layer_that_sets_nothing_leaves_the_style():
    assert overlay(OWN, DifferentialFormat()) is OWN


def test_each_property_the_layer_sets_replaces_the_cells():
    layer = DifferentialFormat(
        bold=False, color="0000FF", size=20.0, number_format="0%", h_align="center"
    )
    got = overlay(OWN, layer)
    assert (got.font.bold, got.font.italic, got.font.color, got.font.size) == (
        False, True, "0000FF", 20.0,
    )  # fmt: skip
    assert (got.number_format, got.h_align) == ("0%", "center")


def test_sides_are_replaced_one_at_a_time():
    got = overlay(OWN, DifferentialFormat(bottom=Side("thin", "FF0000")))
    assert got.borders.bottom == Side("thin", "FF0000")
    assert got.borders.left == Side("thick", "000000")


def test_a_solid_fill_over_an_own_pattern_replaces_its_background_only():
    patterned = CellStyle("General", OWN.font, fill_spec=Pattern("darkGrid", "FF0000", "FFFF00"))
    got = overlay(patterned, DifferentialFormat(fill=Pattern("solid", "00FF00")))
    assert got.fill_spec == Pattern("darkGrid", "FF0000", "00FF00")
    assert got.fill == got.fill_spec.color
    plain = overlay(OWN, DifferentialFormat(fill=Pattern("solid", "00FF00")))
    assert (plain.fill, plain.fill_spec) == ("00FF00", Pattern("solid", "00FF00"))


def test_underline_none_removes_the_cells():
    underlined = CellStyle("General", Font("Calibri", 11.0, underline="single"))
    assert overlay(underlined, DifferentialFormat(underline="none")).font.underline is None
