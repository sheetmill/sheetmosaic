"""The screen suite ``cf_icons`` (icon sets, ARCHITECTURE.md §4.21), without Excel.

The workbook is built and laid out with sheetmosaic. Each number takes the icon Excel draws in
``tests/captures/cf_icons.tsv`` (Excel for Mac, which draws its own artwork) and
``tests/captures/windows/cf_icons.tsv``: in the ``sets`` rows cell k shows the set's icon k (the
thresholds are the numbers 2 to n); elsewhere the set is ``3TrafficLights1``, whose three icons
Excel draws in three hues, read from the capture. Text and blanks take no icon, and
``showValue="0"`` leaves the icon without its value.
"""

import pytest
from capture import cf_icons as suite

import sheetmosaic

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_icons.tsv",
}


def _light(colors):
    """``3TrafficLights1``'s icon from its most common colors, by hue: 0 red, 1 amber, 2 green.

    Windows draws each light in one color (D65532, EAC282, 68A490); the Mac shades them, so the
    hue of the saturated colors among the three decides.
    """
    votes = []
    for part in colors.split():
        r, g, b = (int(part[i : i + 2], 16) for i in (0, 2, 4))
        if max(r, g, b) - min(r, g, b) < 40:
            continue  # a highlight or an outline, no hue
        votes.append(2 if g > r else 1 if g > 0.7 * r and b < 0.75 * g else 0)
    return max(set(votes), key=votes.count)


def _captured(platform):
    rows = [
        line.split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    return {r[2]: dict(zip(rows[0], r, strict=True)) for r in rows[1:]}


def _position(cell):
    """``"F12"`` as (12, 6)."""
    letters = cell.rstrip("0123456789")
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    return int(cell[len(letters) :]), column


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_icons") / "cf_icons.xlsx"
    suite.build(path)
    return path


def _expected(case, k, value, record):
    """The icon Excel draws, as sheetmosaic indexes it, or ``None``."""
    if not isinstance(value, int | float) or isinstance(value, bool):
        return None  # text and blanks take none; a text cell's ink is its text
    if case.group == "sets":
        assert record["icon_colors"], record["cell"]
        return k
    return _light(record["icon_colors"])


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_number_takes_the_icon_excel_draws(built, platform):
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    wrong = []
    for case in suite.CASES:
        row = suite.row_of(case)
        for k, value in enumerate(case.values):
            cell = f"{suite.SLOTS[k]}{row}"
            icon = rendered.cell(*_position(cell)).icon
            want = _expected(case, k, value, captured[cell])
            got = None if icon is None else icon.index
            if got != want or (icon is not None and icon.icon_set != case.icon_set):
                wrong.append((case.name, cell, want, got))
    assert wrong == []


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_show_value_0_draws_the_icon_alone(built, platform):
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    case = next(c for c in suite.CASES if c.name == "showValue 0")
    for k in range(len(case.values)):
        cell = f"{suite.SLOTS[k]}{suite.row_of(case)}"
        shown = rendered.cell(*_position(cell))
        assert (captured[cell]["text_left"], shown.text, shown.value_shown) == ("", "", False)
