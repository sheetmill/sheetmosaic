"""The capture suite ``cf_bars_ext`` (data bars with the Excel 2010 extension, ARCHITECTURE.md
§4.21), without Excel: the workbook reads back as built."""

import pytest
from capture import cf_bars_ext as suite

import sheetmosaic
from sheetmosaic._read_conditional import NOT_COMPUTED

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_bars_ext") / "cf_bars_ext.xlsx"
    assert len(suite.build(path)) == len(suite.cases())
    return path


def test_each_case_is_one_rule_extended_where_it_says(built):
    rules = sheetmosaic.read(built, platform="mac").conditional_formats
    assert len(rules) == len(suite.CASES)
    for rule, case in zip(rules, suite.CASES, strict=True):
        assert rule.type == "dataBar"
        if case.ext is None:  # a 2007 bar alone: computed, its showValue read
            assert rule.status == "shown", case.name
            assert rule.data_bar.show_value == case.show_value, case.name
        elif "minLength" in case.ext:  # lengths other than 0 and 100: no rule captured yet
            assert rule.status == NOT_COMPUTED, case.name
        else:
            assert rule.status == "shown", case.name
            assert rule.data_bar.extension, case.name


def test_the_extension_is_joined_to_each_extended_rule(built):
    import zipfile

    with zipfile.ZipFile(built) as archive:
        text = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
    extended = [k for k, case in enumerate(suite.CASES) if case.ext is not None]
    for k in extended:
        assert text.count(suite._id(k)) == 2  # the base rule's x14:id and the extension rule's id
    assert text.count(f'<ext uri="{suite.URI}"') == 1
    assert text.count('<x14:cfRule type="dataBar"') == len(extended)
    assert 'direction="rightToLeft"' in text
    assert '<x14:negativeBorderColor rgb="FF00B050" />' in text


def test_the_cases_fit_one_window_on_both_platforms():
    # Windows' window holds about 40 rows of 20 pt under its ribbon at zoom 100.
    assert (suite.LAST_ROW - suite.TOP + 1) * 20 < 700


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_bars_ext.tsv",
}


def _captured(platform):
    lines = [
        line
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    names = lines[0].split("\t")
    records = (dict(zip(names, line.split("\t"), strict=True)) for line in lines[1:])
    return {r["cell"]: r for r in records}


def _position(cell):
    letters = cell.rstrip("0123456789")
    return int(cell[len(letters) :]), ord(letters) - 64


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_data_bar_with_show_value_0_hides_the_value_as_excel_does(built, platform):
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    checked = 0
    for case, cell, _ in suite.cases():
        if case.group != "shown":
            continue
        drawn_text = int(captured[cell]["text_ink"]) > 0
        assert drawn_text == case.show_value, cell
        assert rendered.cell(*_position(cell)).value_shown == drawn_text, cell
        checked += 1
    assert checked == 6


SHORT = (
    "Excel for Mac draws this 2007 bar's 90 % 189 pt long of a 213 pt room, where cf_bars' 90 % "
    "bar in the same room is 192, as sheetmosaic draws it; the 10 % and 46 % bars of the same rule "
    "match, and Windows matches: the cause is not found"
)
KNOWN = {("mac", "I21"): SHORT, ("mac", "I25"): SHORT}
"""Known deviations of the bar's box: (platform, cell) and the reason."""


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_bar_box_and_axis_box_place_every_captured_bar(built, platform):
    from sheetmosaic._conditional_model import BAR_UNIT, axis_box, bar_box

    unit = BAR_UNIT[platform]
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    wrong = []
    for case, cell, _ in suite.cases():
        if case.ext is not None and "minLength" in case.ext:
            continue
        record = captured[cell]
        width = float(record["inside_width"]) + unit
        height = float(record["inside_height"]) + unit
        bar = rendered.cell(*_position(cell)).data_bar
        box = None if bar is None else bar_box(bar, width, height, platform)
        axis = None if bar is None else axis_box(bar, width, height, platform)
        if box is None:
            got = None
        else:
            left, _, wide, _ = box
            got = (left - unit, left - unit + wide)
        first = record["runs"].split(" ")[0].split("-") if record["runs"] else None
        want = (
            (float(first[0]), float(first[1]))  # the bar's own run: a shown value's text follows
            if first and record["bar_left"] != record["axis_left"]
            else None
        )
        if record["axis_left"] and want is not None:  # the axis's unit is not the bar's
            if want[0] == float(record["axis_left"]):
                want = (float(record["axis_right"]), want[1])
            elif want[1] == float(record["axis_right"]):
                want = (want[0], float(record["axis_left"]))
        if got != want and (platform, cell) not in KNOWN:
            wrong.append((cell, "bar", got, want))
        got_axis = None if axis is None else (axis[0] - unit, axis[0] - unit + axis[2])
        want_axis = (
            (float(record["axis_left"]), float(record["axis_right"]))
            if record["axis_left"]
            else None
        )
        if got_axis != want_axis:
            wrong.append((cell, "axis", got_axis, want_axis))
        if axis is not None and bar.axis_color != record["axis_color"]:
            wrong.append((cell, "axis color", bar.axis_color, record["axis_color"]))
        if box is not None:
            if not bar.gradient and bar.color != record["color_start"]:
                wrong.append((cell, "fill", bar.color, record["color_start"]))
            edge = bar.border or bar.color
            if not bar.gradient and edge != record["edge_color"]:
                wrong.append((cell, "edge", edge, record["edge_color"]))
    assert wrong == [], "\n".join(map(str, wrong))


@pytest.mark.excel
def test_the_known_deviations_are_still_deviations(built):
    from sheetmosaic._conditional_model import BAR_UNIT, bar_box

    rendered = sheetmosaic.read(built, platform="mac").layout("excel")
    for platform, cell in KNOWN:
        record = _captured(platform)[cell]
        unit = BAR_UNIT[platform]
        width = float(record["inside_width"]) + unit
        height = float(record["inside_height"]) + unit
        left, _, wide, _ = bar_box(
            rendered.cell(*_position(cell)).data_bar, width, height, platform
        )
        assert left - unit + wide != float(record["runs"].split(" ")[0].split("-")[1]), cell


def test_html_draws_the_axis_dashed_and_the_border_under_the_fill(built):
    import re

    html = sheetmosaic.render(sheetmosaic.read(built, platform="windows"), "html")
    images = re.findall(r"background-image:([^;\"]*)", html)
    axes = [i for i in images if i.startswith("repeating-linear-gradient(#000000")]
    # the axis is drawn in every cell of a rule that has one, a zero's included
    with_axis = {"axis automatic", "axis middle", "negative border", "axis off center"}
    assert len(axes) == sum(len(c.values) for c in suite.CASES if c.name in with_axis)
    red = [i for i in images if i.startswith("repeating-linear-gradient(#FF0000")]
    assert len(red) == 5  # negative fill the positive's: the axis in the negative fill
    bordered = [i for i in images if "linear-gradient(#FF0000,#FF0000)" in i]
    assert len(bordered) == 4 + 4 + 2  # two bordered cases' bars, the negative border's positives
    assert all(i.index("linear-gradient(to right") < i.index("#FF0000,#FF0000") for i in bordered)
