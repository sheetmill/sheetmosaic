"""The capture suite ``picture_content`` (what Excel draws inside a picture's box,
ARCHITECTURE.md §4.22), without Excel: the workbook reads back as built."""

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

from capture import picture_content as suite

import sheetmosaic


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_content") / "picture_content.xlsx"
    suite.build(path)
    return path


@pytest.fixture(scope="module", params=["mac", "windows"])
def sheet(built, request):
    return sheetmosaic.read(built, ref="A1:AA52", platform=request.param)


def test_every_picture_reads_back_in_z_order(sheet):
    names = [p.name.rsplit(" ", 1)[0] for p in sheet.pictures]
    expected = []
    for case in suite.CASES:
        for pic in case.pics:
            # A choice Excel knows is read; one requiring an unknown namespace gives its fallback.
            choice = pic.fallback is not None and pic.requires == "a14"
            expected.append(f"{case.name} choice" if choice else case.name)
    assert names == expected


def test_the_transforms_read_back_as_written(sheet):
    found = {p.name.rsplit(" ", 1)[0]: p for p in sheet.pictures}
    assert found["left 25"].crop == (0.25, 0.0, 0.0, 0.0)
    assert found["left -25"].crop == (-0.25, 0.0, 0.0, 0.0)
    assert (found["flipH rotated 90"].rotation, found["flipH rotated 90"].flip_h) == (90.0, True)
    assert found["svg over its fallback"].image.svg is not None
    assert found["bmp"].image.data.startswith(b"BM")
    assert found["hidden"].hidden


def test_each_case_lies_inside_its_own_region(sheet):
    rendered = sheet.layout("excel")
    xs = {c.index: c.x_pt for c in rendered.columns}
    ys = {r.index: r.y_pt for r in rendered.rows}
    by_name = {}
    for draw in rendered.pictures:
        name = draw.picture.name.rsplit(" ", 1)[0].removesuffix(" choice")
        by_name.setdefault(name, []).append(draw)
    for case in suite.CASES:
        column, row = suite.region(case)
        left, right, top, bottom = xs[column], xs[column + 4], ys[row], ys[row + 7]
        for draw in by_name.get(case.name, []):
            # room for a rotation of 30 or 45 degrees and a 6 pt line about the box's center
            cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
            turned = draw.picture.rotation % 180 != 0
            half = (draw.width**2 + draw.height**2) ** 0.5 / 2
            reach_x = (half if turned else draw.width / 2) + 3
            reach_y = (half if turned else draw.height / 2) + 3
            assert left < cx - reach_x < cx + reach_x < right, case.name
            assert top < cy - reach_y < cy + reach_y < bottom, case.name


def test_the_z_order_cases_overlap_on_both_platforms(sheet):
    rendered = sheet.layout("excel")
    for case in (c for c in suite.CASES if c.group == "zorder"):
        boxes = [d for d in rendered.pictures if d.picture.name.startswith(case.name)]
        assert len(boxes) == 3
        for a in boxes:
            for b in boxes:
                overlap_x = min(a.left + a.width, b.left + b.width) - max(a.left, b.left)
                overlap_y = min(a.top + a.height, b.top + b.height) - max(a.top, b.top)
                assert min(overlap_x, overlap_y) > 10, case.name


def test_no_case_draws_the_markers_magenta():
    colors = {c for case in suite.CASES for c in case.colors} | {suite.LINE}
    for color in colors:
        assert sum((a - b) ** 2 for a, b in zip(color, (255, 0, 255), strict=True)) > 100**2


# --- the captures (tests/captures/picture_content.tsv and its Windows twin)

CAPTURES = {
    "mac": Path(__file__).parent / "captures" / "picture_content.tsv",
    "windows": Path(__file__).parent / "captures" / "windows" / "picture_content.tsv",
}
QUADRANT = {"FF0000": (0, 0), "00A000": (1, 0), "0000FF": (0, 1), "FFC000": (1, 1)}
TOLERANCE = 1.0
"""Points between a quadrant's centroid and where the frame puts it: median 0.52 and 0.375, 90th
percentile 0.75 and 0.5 (Mac and Windows), the centroid of the pixels within 40 of a color
leaving out the blended ones at its edges."""
PINNED = {"png"}
"""The first region (B2) measures a device pixel high on both platforms: the magenta marker in B1
is a fill, which hides B2's top gridline (as in ``picture_place``): 1.25 and 1.125 pt."""


def captured(platform):
    lines = [
        line.rstrip("\n").split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines(keepends=True)
        if not line.startswith("#")
    ]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


@pytest.fixture(scope="module", params=["mac", "windows"])
def capture(built, request):
    sheet = sheetmosaic.read(built, ref="A1:AA52", platform=request.param)
    draws = {d.picture.name.rsplit(" ", 1)[0]: d for d in sheet.layout("excel").pictures}
    return draws, captured(request.param)


def test_each_quadrant_lies_where_the_frame_puts_it(capture):
    from sheetmosaic._pass_pictures import frame, point

    draws, rows = capture
    errors = {}
    for row in rows:
        if row["ink"] not in QUADRANT or not row["cx"] or row["group"] in ("zorder", "alternate"):
            continue
        found = frame(draws[row["case"]])
        qx, qy = QUADRANT[row["ink"]]
        left, top, right, bottom = found.crop
        u = (max(qx / 2, left) + min(qx / 2 + 0.5, 1 - right)) / 2  # the part of it shown
        v = (max(qy / 2, top) + min(qy / 2 + 0.5, 1 - bottom)) / 2
        x, y = point(found, u, v)
        errors[row["case"], row["ink"]] = max(abs(x - float(row["cx"])), abs(y - float(row["cy"])))
    assert len(errors) == 104
    over = {key: round(e, 3) for key, e in errors.items() if e > TOLERANCE}
    assert {case for case, _ in over} <= PINNED, over
    assert all(errors[case, ink] < TOLERANCE + 0.5 for case, ink in errors if case in PINNED)


def _pixels(rows, case):
    return {row["ink"]: int(row["pixels"]) for row in rows if row["case"] == case}


def test_what_is_drawn_of_each_kind(capture):
    _, rows = capture
    svg = _pixels(rows, "svg over its fallback")
    assert all(svg[suite._hex(c)] > 0 for c in suite.QUADRANTS)  # the SVG is drawn
    assert all(svg[suite._hex(c)] == 0 for c in suite.FALLBACK)  # not its fallback
    half = next(r for r in rows if r["case"] == "half opaque" and r["ink"] == "ink")
    assert half["median"] == "7F7FFF"  # blended over the paper
    assert _pixels(rows, "hidden")["ink"] == 0
    choice = _pixels(rows, "choice a14")
    assert choice["E6194B"] > 0 == choice["3CB44B"]
    unknown = _pixels(rows, "choice unknown")
    assert unknown["E6194B"] == 0 < unknown["3CB44B"]  # the fallback


def test_z_order_is_file_order_across_anchor_kinds(capture):
    _, rows = capture
    for case, top in (("absolute two-cell one-cell", suite.THREE),
                      ("one-cell absolute two-cell", suite.TWO)):  # fmt: skip
        found = _pixels(rows, case)
        # the last picture in the file is whole; the earlier ones lie beneath it
        assert found[suite._hex(top)] == max(found[suite._hex(c)] for c in suite.ZORDER)


def test_a_line_lies_wholly_outside_the_box(capture):
    draws, rows = capture
    for case, width in (("1 pt", 1.0), ("6 pt", 6.0), ("1 pt crop -25", 1.0)):
        draw = draws[case]
        line = next(r for r in rows if r["case"] == case and r["ink"] == suite._hex(suite.LINE))
        edges = (float(line["left"]), float(line["top"]), float(line["right"]),
                 float(line["bottom"]))  # fmt: skip
        box = (draw.left - width, draw.top - width, draw.left + draw.width + width,
               draw.top + draw.height + width)  # fmt: skip
        assert max(abs(a - b) for a, b in zip(edges, box, strict=True)) <= TOLERANCE, case


def _style(text):
    return dict(part.split(":", 1) for part in text.split(";") if part)


def _quadrants_in_html(page):
    """Each picture's quadrant centroids as the page draws them, by CSS's transform rules (the
    origin at the element's center, the last function applied first), in points."""
    import math
    import re

    found = {}
    pattern = re.compile(
        r'<div class="sp-pictures" style="([^"]+)">|'
        r'<img class="sp-picture" alt="" src="[^"]+" style="([^"]+)">|'
        r'<div class="sp-picture" style="([^"]+)"><div class="sp-frame" style="([^"]+)">'
        r'<img class="sp-image" alt="" src="[^"]+" style="([^"]+)">'
    )
    origin = (0.0, 0.0)
    k = 0
    for match in pattern.finditer(page):
        if match[1]:
            clip = _style(match[1])
            origin = (float(clip["left"][:-2]), float(clip["top"][:-2]))
            continue
        box = _style(match[2] or match[3])
        bx = origin[0] + float(box["left"][:-2])
        by = origin[1] + float(box["top"][:-2])
        if match[2]:
            frame_ = {"left": "0px", "top": "0px", "width": box["width"], "height": box["height"]}
            image = frame_
        else:
            frame_, image = _style(match[4]), _style(match[5])
        fx, fy = (float(frame_[e][:-2]) for e in ("left", "top"))
        fw, fh = (float(frame_[e][:-2]) for e in ("width", "height"))
        ix, iy, iw, ih = (float(image[e][:-2]) for e in ("left", "top", "width", "height"))
        steps = re.findall(r"(\w+)\(([^)]*)\)", frame_.get("transform", ""))

        def drawn(u, v, ix=ix, iy=iy, iw=iw, ih=ih, fw=fw, fh=fh, steps=steps):
            # a point of the image in the frame, about its center, through each function of the
            # transform from the last to the first, as CSS applies them
            dx, dy = ix + u * iw - fw / 2, iy + v * ih - fh / 2
            for name, args in reversed(steps):
                if name == "rotate":
                    turn = math.radians(float(args.removesuffix("deg")))
                    dx, dy = (
                        dx * math.cos(turn) - dy * math.sin(turn),
                        dx * math.sin(turn) + dy * math.cos(turn),
                    )
                else:
                    sx, sy = (int(a) for a in args.split(","))
                    dx, dy = dx * sx, dy * sy
            return fw / 2 + dx, fh / 2 + dy

        quadrants = {}
        for ink, (qx, qy) in QUADRANT.items():
            # the part of the quadrant inside the frame: the crop shows only that
            lo_u, hi_u = max(qx / 2, -ix / iw), min(qx / 2 + 0.5, (fw - ix) / iw)
            lo_v, hi_v = max(qy / 2, -iy / ih), min(qy / 2 + 0.5, (fh - iy) / ih)
            x, y = drawn((lo_u + hi_u) / 2, (lo_v + hi_v) / 2)
            quadrants[ink] = ((bx + fx + x) * 0.75, (by + fy + y) * 0.75)
        found[k] = quadrants
        k += 1
    return found


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_html_draws_each_quadrant_where_excel_does(built, platform):
    sheet = sheetmosaic.read(built, ref="A1:AA52", platform=platform)
    page = sheetmosaic.render(sheet, "html", on_notice="ignore")
    drawn = _quadrants_in_html(page)
    names = [d.picture.name.rsplit(" ", 1)[0] for d in sheet.layout("excel").pictures]
    errors = {}
    for row in captured(platform):
        if row["ink"] not in QUADRANT or not row["cx"] or row["group"] in ("zorder", "alternate"):
            continue
        x, y = drawn[names.index(row["case"])][row["ink"]]
        errors[row["case"], row["ink"]] = max(abs(x - float(row["cx"])), abs(y - float(row["cy"])))
    assert len(errors) == 104
    over = {key: round(e, 3) for key, e in errors.items() if e > TOLERANCE}
    assert {case for case, _ in over} <= PINNED, over
