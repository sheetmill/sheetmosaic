"""The capture suite ``cf_icons_ext`` (the Excel 2010 extension's icon sets, ARCHITECTURE.md
§4.21), without Excel: the workbook reads back as built."""

import pytest
from capture import cf_icons_ext as suite

import sheetmosaic

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_icons_ext") / "cf_icons_ext.xlsx"
    assert len(suite.build(path)) == len(suite.cases())
    return path


def test_each_case_is_one_extension_rule_as_written(built):
    rules = sheetmosaic.read(built, platform="mac").conditional_formats
    assert len(rules) == len(suite.CASES)
    for rule, case in zip(rules, suite.CASES, strict=True):
        assert rule.type == "iconSet", case.name
        icons = rule.icon_set
        assert icons.icon_set == case.icon_set, case.name
        assert icons.custom == bool(case.icons), case.name
        assert icons.reverse == case.reverse, case.name
        assert icons.show_value == case.show_value, case.name
        assert [c.value for c in icons.cfvos] == ["0", *map(str, range(2, case.count + 1))]


def test_the_window():
    assert len(suite.cases()) == 3 + 3 + 5 + 4 * 3
    assert len(suite.CASES) == suite.LAST_ROW - suite.TOP + 1


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_icons_ext.tsv",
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
    return int(cell[1:]), ord(cell[0]) - 64


def _row(captured, case):
    return [captured[cell] for c, cell, _ in suite.cases() if c is case]


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_reverse_leaves_custom_icons_alone_and_no_icons_draws_nothing(platform):
    captured = _captured(platform)
    by_name = {case.name: case for case in suite.CASES}
    mix, reversed_mix = _row(captured, by_name["mix"]), _row(captured, by_name["mix reversed"])
    assert [r["icon_colors"] for r in reversed_mix] == [r["icon_colors"] for r in mix]
    assert _row(captured, by_name["mix with no icon"])[1]["icon_left"] == ""


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_cell_takes_the_icon_excel_draws(built, platform):
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    for case, cell, value in suite.cases():
        icon = rendered.cell(*_position(cell)).icon
        got = None if icon is None else (icon.icon_set, icon.index)
        want = case.icons[value - 1] if case.icons else (case.icon_set, value - 1)
        if want[0] == "NoIcons":
            want = None
        assert got == want, cell
        assert (got is None) == (captured[cell]["icon_left"] == ""), cell
    statuses = {r.status for r in sheetmosaic.read(built, platform=platform).conditional_formats}
    assert statuses == {"shown"}
