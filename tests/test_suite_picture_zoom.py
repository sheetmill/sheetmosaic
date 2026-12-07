"""The capture suite ``picture_zoom`` (whether Excel scales a picture with the zoom,
ARCHITECTURE.md §4.22), without Excel: the workbook reads back as built."""

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

from capture import picture_zoom as suite

import sheetmosaic


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_zoom") / "picture_zoom.xlsx"
    suite.build(path)
    return path


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_case_lies_inside_its_own_region_on_both_platforms(built, platform):
    rendered = sheetmosaic.read(built, ref="A1:J12", platform=platform).layout("excel")
    xs = {c.index: c.x_pt for c in rendered.columns}
    ys = {r.index: r.y_pt for r in rendered.rows}
    draws = {d.picture.name.rsplit(" ", 1)[0]: d for d in rendered.pictures}
    assert list(draws) == [case.name for case in suite.CASES]
    for case in suite.CASES:
        (first, last), draw = case.region, draws[case.name]
        left = xs[ord(first[0]) - 64]
        right = xs[ord(last[0]) - 64 + 1]
        top, bottom = ys[int(first[1:])], ys[int(last[1:]) + 1]
        assert left < draw.left < draw.left + draw.width < right, case.name
        assert top < draw.top < draw.top + draw.height < bottom, case.name


def test_no_two_cases_share_a_color():
    shades = list(suite.colors().values())
    assert len(set(shades)) == len(shades)


CAPTURES = {
    "mac": Path(__file__).parent / "captures" / "picture_zoom.tsv",
    "windows": Path(__file__).parent / "captures" / "windows" / "picture_zoom.tsv",
}


def captured(platform):
    lines = [
        line.split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


def errors(built, platform):
    rendered = sheetmosaic.read(built, ref="A1:J12", platform=platform).layout("excel")
    draws = {d.picture.name.rsplit(" ", 1)[0]: d for d in rendered.pictures}
    found = {}
    for row in captured(platform):
        d = draws[row["case"]]
        box = (d.left, d.top, d.left + d.width, d.top + d.height)
        edges = [float(row[e]) for e in ("left", "top", "right", "bottom")]
        found[row["zoom"], row["case"]] = max(abs(a - b) for a, b in zip(edges, box, strict=True))
    return found


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_picture_scales_with_the_zoom_as_the_layout_places_it(built, platform):
    # In sheet points every edge lies within a device pixel of the layout's box at both zooms
    # (Mac: 0.46 to 0.49 pt at 100, 0.23 to 0.25 at 200; Windows: 0.04 to 0.44): the picture
    # scales with the sheet.
    found = errors(built, platform)
    assert len(found) == 8
    assert max(found.values()) < 0.5, found
