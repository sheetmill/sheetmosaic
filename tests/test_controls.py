"""Form controls read with the state Excel shows (§4.25), on the suite ``controls``' workbooks."""

import pytest

import sheetmosaic

pytest.importorskip("openpyxl")
from capture import controls as suite


@pytest.fixture(scope="module")
def sheets(tmp_path_factory):
    folder = tmp_path_factory.mktemp("controls")
    paths = dict(zip(suite.WINDOWS, suite.build(folder), strict=True))
    return {window: sheetmosaic.read(path) for window, path in paths.items()}


def _named(sheets, window):
    return dict(zip((c.name for c in suite._of(window)), sheets[window].controls, strict=True))


def test_every_kind_is_read_in_its_state(sheets):
    found = _named(sheets, "kinds")
    assert [c.kind for c in sheets["kinds"].controls[:3]] == ["button", "button", "check_box"]
    assert found["check unchecked"].checked == "unchecked"
    assert found["check mixed"].checked == "mixed"
    assert found["radio checked"].checked == "checked"
    assert found["drop third"].selected == (3,)
    assert found["drop third"].items == ("one", "two", "three", "four", "five")
    assert found["drop none"].selected == ()
    assert found["list first and third"].selected == (1, 3)
    assert found["button"].text == "Press"
    assert found["drop third"].text is None
    assert found["check flat"]._flat
    # the VML anchor (2, 0, 2, 0, 3, 32, 3, 14), its pixels 0.75 pt on Windows
    anchor = found["button"].anchor
    assert (anchor.kind, anchor.from_.column, anchor.to.column_offset) == ("twoCell", 2, 32 * 9525)


def test_a_linked_cell_wins_over_the_state_of_a_control_of_vml_only(sheets):
    # captured on both platforms (controls): the check boxes and the drop-down; the scroll
    # bar on Windows
    found = _named(sheets, "values")
    assert found["check checked, link false"].checked == "unchecked"
    assert found["check unchecked, link true"].checked == "checked"
    assert found["drop third, link first"].selected == (1,)
    assert found["scroll 30, link 80"].value == 80
    assert found["check checked, link false"].linked_cell == f"${suite.LINKS}$8"


def test_a_properties_part_wins_over_the_vml_copy_and_the_linked_cell(sheets):
    found = _named(sheets, "props")
    assert found["check: VML unchecked, properties checked"].checked == "checked"
    assert found["check: VML checked, properties unchecked"].checked == "unchecked"
    assert found["drop: VML second, properties fourth"].selected == (4,)
    assert found["scroll: VML 30, properties 80"].value == 80
    assert found["check: properties checked, link false"].checked == "checked"


def test_the_entrys_anchor_wins_over_the_vml_anchor(sheets):
    found = _named(sheets, "props")["check: anchors apart"]
    k = [c.name for c in suite._of("props")].index("check: anchors apart")
    column, _, row, *_ = suite.anchor(k, suite._of("props")[k])
    assert (found.anchor.from_.column, found.anchor.from_.row) == (column + 1, row + 2)


def test_a_controls_drawing_entry_is_its_place_not_a_shape(sheets):
    sheet = sheets["lists"]
    assert [s.name.rsplit(" ", 1)[0] for s in sheet.shapes] == [
        "button between two rectangles 0",
        "button between two rectangles 1",
        "check between two rectangles 0",
        "check between two rectangles 1",
    ]
    button = _named(sheets, "lists")["button between two rectangles"]
    first, second = sheet.shapes[:2]
    assert first._order < button._order < second._order
    assert "drawing.shape" not in {n.code for n in sheet.notices}


def test_a_control_past_a_given_range_is_cut_or_left_out(tmp_path):
    # the window kinds' first control, a button over C3:D4, cut by A1:C3; the others outside it
    path = suite.build(tmp_path)[0]
    rendered = sheetmosaic.read(path, ref="A1:C3").layout("excel")
    codes = {n.code: n.count for n in rendered.notices}
    assert codes["control.cut"] == 1
    assert codes["control.outside"] == len(suite._of("kinds")) - 1
    assert len(rendered.controls) == 1


def test_a_control_xlio_does_not_read_is_reported(sheets):
    # Excel for Mac wrote the drop-down it added by script as a v:rect, which xlio does not read
    sheet = sheets["made"]
    assert [c.kind for c in sheet.controls] == ["list_box"]
    assert {n.code: n.count for n in sheet.notices}["drawing.other"] == 1
