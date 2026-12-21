"""The chart layout against Excel's own numbers for its charts (suite ``charts``, §4.27).

``capture/charts.py`` builds the workbooks (committed in ``tests/captures/charts/``); Excel for
Mac's object model and Excel for Windows' ``read_chart`` give each chart's boxes, scales, points
and data labels (``tests/captures/charts.tsv``, ``tests/captures/windows/charts.tsv``). Boxes are
compared side by side within 0.5 points, scales exactly; a line or scatter point by its center.
"""

from __future__ import annotations

import math
from collections import defaultdict
from pathlib import Path

import pytest

import sheetmosaic

ROOT = Path(__file__).resolve().parents[1]
FILES = ROOT / "tests" / "captures" / "charts"
CAPTURES = {
    "mac": ROOT / "tests" / "captures" / "charts.tsv",
    "windows": ROOT / "tests" / "captures" / "windows" / "charts.tsv",
}
CLOSE = 0.5
"""Points: how far a box's side may be from Excel's."""


def read_capture(path: Path) -> dict[str, dict[str, list[float] | None]]:
    """The capture's parts, case by case (a part Excel has not: ``None``)."""
    found: dict[str, dict[str, list[float] | None]] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or not line or line == "case\tpart\tvalue":
            continue
        case, part, value = [*line.split("\t"), ""][:3]
        numbers: list[float] | None = None
        if not value.startswith("ERR"):  # a number Excel has not ("missing value"): NaN
            numbers = [_number(v) for v in value.split(",")]
        found.setdefault(case, {})[part] = numbers
    return found


def _number(text: str) -> float:
    try:
        return float(text)
    except ValueError:
        return math.nan


def cases() -> list[tuple[str, str, str, str]]:
    """(case, group, workbook, sheet) for every case, from the capture tooling's list."""
    from capture import charts

    return [
        (case.name, case.group, name, f"c{k}")
        for name, part in charts.workbooks()
        for k, case in enumerate(part)
    ]


def layouts(platform: str) -> dict[str, tuple[str, dict[str, object]]]:
    """Each case's kind and the layout sheetmosaic gives its chart on ``platform``."""
    out: dict[str, tuple[str, dict[str, object]]] = {}
    books: dict[str, list[tuple[str, str]]] = defaultdict(list)
    for case, _, name, sheet in cases():
        books[name].append((case, sheet))
    for name, listed in books.items():
        with sheetmosaic.open(FILES / name, platform=platform) as book:
            for case, sheet in listed:
                found = book.sheet(sheet)
                kind = (found.charts[0].kind or "none") if found.charts else "none"
                draws = found.layout("excel").charts
                out[case] = (kind, dict(draws[0]._layout) if draws else {})
    return out


def compare(
    platform: str, excel: dict[str, dict[str, list[float] | None]]
) -> dict[str, list[tuple[str, float]]]:
    """Each element's largest side error, case by case, by ``element kind`` (points; a scale
    0 when exact, else infinity; a line's or scatter's point by its center)."""
    errors: dict[str, list[tuple[str, float]]] = defaultdict(list)

    def worst(ours: object, theirs: list[float]) -> float:
        assert isinstance(ours, tuple | list)
        # Excel for Mac gives an axis title's left and top, its width and height not (NaN)
        pairs = zip(ours, theirs[: len(ours)], strict=True)
        return max((abs(a - b) for a, b in pairs if not math.isnan(b)), default=0.0)

    for case, (kind, layout) in layouts(platform).items():
        read = excel.get(case)
        if read is None:
            continue
        if not layout:
            errors[f"not drawn {kind}"].append((case, math.inf))
            continue
        side, under = (
            ("category.title", "value.title")
            if kind == "bar"
            else ("value.title", "category.title")
        )
        for element, part in (("plot", "plot.inside"), ("title", "title"), ("legend", "legend"),
                              ("side_title", side), ("under_title", under)):  # fmt: skip
            ours, theirs = layout.get(element), read.get(part)
            if ours is None and theirs is None:
                continue
            if ours is None or theirs is None:
                errors[f"{element} presence {kind}"].append((case, math.inf))
                continue
            errors[f"{element} {kind}"].append((case, worst(ours, theirs)))
        for element, part in (("value_scale", "value.scale"), ("x_scale", "category.scale")):
            ours, theirs = layout.get(element), read.get(part)
            if ours is None or theirs is None or kind == "pie":
                continue
            assert isinstance(ours, tuple)
            same = all(
                math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-12)
                for a, b in zip(ours, theirs[:3], strict=True)
            )
            errors[f"{element} {kind}"].append((case, 0.0 if same else math.inf))
        for k, ours in enumerate(layout.get("entries") or [], 1):  # type: ignore[arg-type]
            theirs = read.get(f"legend.entry{k}")
            if theirs is not None and not any(math.isnan(v) for v in theirs):
                errors[f"legend entries {kind}"].append((case, worst(ours, theirs)))
        points = layout.get("points") or {}
        assert isinstance(points, dict)
        for key, ours in points.items():
            theirs = read.get(key)
            if theirs is None or any(math.isnan(v) for v in theirs):
                continue
            label = key.endswith(".label")
            if kind in ("line", "scatter") and not label:
                center = [theirs[0] + theirs[2] / 2, theirs[1] + theirs[3] / 2]
                errors[f"points {kind}"].append((case, worst(ours[:2], center)))
            else:
                errors[f"{'labels' if label else 'bars'} {kind}"].append(
                    (case, worst(ours, theirs))
                )
    return errors


KNOWN: dict[str | tuple[str, str], str] = {
    "categories_skipped_0": "skipped category labels: Excel's plot is 3.3 points narrower (its "
    "right edge moves with the labels it shows; reported as chart.labels)",
    "categories_skipped_1": "the same, 3.4 points",
    ("fonts_22", "legend entries column"): "a legend in Georgia 11: Excel puts its third entry 1.4 "
    "points farther than the equal spacing, the entries' widths it reports all equal (cause not "
    "found)",
}
"""Cases whose layout is off by more than :data:`CLOSE`, and why."""


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_layout_is_within_half_a_point_of_excel(platform):
    pytest.importorskip("openpyxl")
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture {path.name} for {platform} yet")
    errors = compare(platform, read_capture(path))
    off = {(case, element) for element, found in errors.items() for case, e in found if e > CLOSE}
    assert {x for x in off if x[0] not in KNOWN and x not in KNOWN} == set()
    assert (
        sum(len(v) for v in errors.values()) > 1400
    )  # every chart, its points too (1,427 on the Mac)
