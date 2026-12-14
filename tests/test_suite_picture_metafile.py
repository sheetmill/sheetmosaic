"""The capture suite ``picture_metafile`` (EMF pictures that wrap one bitmap, ARCHITECTURE.md
§4.22), without Excel: each quadrant of the bitmap lies where the layout's unwrap puts it."""

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

from capture import picture_metafile as suite

import sheetmosaic
from tests.capture_report import REPORT

CAPTURES = {
    "mac": Path(__file__).parent / "captures" / "picture_metafile.tsv",
    "windows": Path(__file__).parent / "captures" / "windows" / "picture_metafile.tsv",
}
TOLERANCE = 2.0
"""Points between a color's centroid and where the layout puts it: median 0.75 and 1.5, 90th
percentile 1.125 and 2.0 (Windows and the Mac). Excel blends an EMF's bitmap at its color edges
over more device pixels than a PNG's, which moves the centroid of the pixels within 40 of a
color; most on a bitmap stretched to 3.6 pt a pixel (``20 by 10 stretched``, 1.875 on Windows)."""
SLIVER = 0.05
"""A color the unwrapped bitmap does not hold, at most this share of the case's largest color:
blended at a clip's edge, as the Mac draws one (half a point of the color clipped away)."""
OUTLIERS: dict[tuple[str, str], str] = {
    ("mac", "mapped as most files"): "Excel for Mac draws it at half its size, in the frame's "
    "top-left quarter, where Windows draws it whole: the Mac leaves out part of its mapping "
    "(likely the viewport's scaling, SCALEVIEWPORTEXTEX); which record is not isolated yet",
}
"""Cases past the tolerance, each with its reason: measured and listed, not held to it."""


def captured(platform):
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture for {platform} yet")
    lines = [line.rstrip("\n").split("\t") for line in path.read_text(encoding="utf-8").splitlines()
             if not line.startswith("#")]  # fmt: skip
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_metafile") / "picture_metafile.xlsx"
    suite.build(path)
    return path


def _centroid(png, ink):
    """Where a color's pixels center in the unwrapped bitmap: fractions of its width and height."""
    from tests.test_metafile import pixels

    width, height, rows = pixels(png)
    color = tuple(int(ink[k : k + 2], 16) for k in (0, 2, 4))
    found = [(x, y) for y, row in enumerate(rows) for x, c in enumerate(row) if c == color]
    if not found:
        return None
    return (sum(x + 0.5 for x, _ in found) / len(found) / width,
            sum(y + 0.5 for _, y in found) / len(found) / height)  # fmt: skip


def errors(built, platform):
    """Each quadrant's (case, color) distance from where the layout puts it, in points."""
    from sheetmosaic._pass_pictures import frame, point

    sheet = sheetmosaic.read(built, ref="A1:AA30", platform=platform)
    draws = {d.picture.name.rsplit(" ", 1)[0]: d for d in sheet.layout("excel").pictures}
    found = {}
    rows = captured(platform)
    largest = {}
    for row in rows:
        if row["ink"] != "ink":
            largest[row["case"]] = max(largest.get(row["case"], 0), int(row["pixels"]))
    for row in rows:
        if row["ink"] == "ink" or not row["cx"]:
            continue
        case = row["case"]
        if case == "png":  # the same bitmap as a PNG, beside them
            continue
        draw = draws[case]
        if draw._image is None:
            found[case, row["ink"]] = None
            continue
        found_at = _centroid(draw._image.data, row["ink"])
        if found_at is None:
            if int(row["pixels"]) > SLIVER * largest[case]:
                found[case, row["ink"]] = None
            continue
        u, v = found_at
        f = frame(draw)
        x, y = point(f, u, v)
        found[case, row["ink"]] = max(abs(x - float(row["cx"])), abs(y - float(row["cy"])))
    return found


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_each_quadrant_lies_where_the_unwrapped_bitmap_puts_it(built, platform):
    found = errors(built, platform)
    assert all(e is not None for e in found.values())  # every color drawn is the bitmap's
    held = {k: e for k, e in found.items() if (platform, k[0]) not in OUTLIERS}
    over = {k: round(e, 3) for k, e in held.items() if e > TOLERANCE}
    assert not over, over
    ordered = sorted(held.values())
    REPORT[f"picture_metafile ({platform})"] = (
        f"picture_metafile, Excel for {'Mac' if platform == 'mac' else 'Windows'}: "
        f"{len(held)} quadrants within {TOLERANCE:g} pt (median {ordered[len(ordered) // 2]:.2f}, "
        f"largest {ordered[-1]:.2f}); {sum(k[0] == platform for k in OUTLIERS)} named outliers"
    )
