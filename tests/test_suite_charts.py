"""The chart layout against Excel's own numbers for its charts (suite ``charts``, §4.27).

``capture/charts.py`` builds the workbooks (committed in ``tests/captures/charts/``); Excel for
Mac's object model and Excel for Windows' ``read_chart`` give each chart's boxes, scales, points
and data labels (``tests/captures/charts.tsv``, ``tests/captures/windows/charts.tsv``). Boxes are
compared side by side within 0.5 points, scales exactly; a line or scatter point by its center.
"""

from __future__ import annotations

import functools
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


REPORTS = {"chart.labels", "chart.scale"}
"""The notices that say a chart's layout is not Excel's for certain."""


@functools.cache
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
                placed = found.layout("excel")
                layout = dict(placed.charts[0]._layout) if placed.charts else {}
                if layout:
                    layout["reported"] = {n.code for n in placed.notices} & REPORTS
                out[case] = (kind, layout)
    return out


def compare(
    platform: str,
    excel: dict[str, dict[str, list[float] | None]],
    drawn: dict[str, tuple[str, dict[str, object]]] | None = None,
) -> dict[str, list[tuple[str, float]]]:
    """Each element's largest side error, case by case, by ``element kind`` (points; a scale
    0 when exact, else infinity; a line's or scatter's point by its center)."""
    errors: dict[str, list[tuple[str, float]]] = defaultdict(list)

    def worst(ours: object, theirs: list[float]) -> float:
        assert isinstance(ours, tuple | list)
        # Excel for Mac gives an axis title's left and top, its width and height not (NaN)
        pairs = zip(ours, theirs[: len(ours)], strict=True)
        return max((abs(a - b) for a, b in pairs if not math.isnan(b)), default=0.0)

    for case, (kind, layout) in (drawn or layouts(platform)).items():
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
        dates, theirs = layout.get("date_scale"), read.get("category.scale")
        if dates is not None and theirs is not None:  # its ends, its major unit
            assert isinstance(dates, tuple)
            same = all(a == b for a, b in zip(dates[:3], theirs[:3], strict=True))
            errors[f"date_scale {kind}"].append((case, 0.0 if same else math.inf))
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


TURNED = (
    "long category labels at 45 degrees: Excel cuts them at a word with an ellipsis, at a length "
    "not found yet (windows of turned_* and ellipsis_*); sheetmosaic reports the chart "
    "(chart.labels). On the Mac Excel wraps eight of the 18, as sheetmosaic does"
)
KNOWN: dict[str | tuple[str, str], str] = {
    "turned_0": TURNED,
    "turned_3": TURNED,
    "turned_4": TURNED,
    "turned_5": TURNED,
    "turned_6": TURNED,
    "turned_9": TURNED,
    "ellipsis_0": "long category labels in a low chart: cut on Windows (as the others, reported); "
    "on the Mac Excel's band is 23 points where sheetmosaic wraps them into 89, reported too",
    **dict.fromkeys((f"ellipsis_{k}" for k in range(1, 12)), TURNED),
    "radar_text_10": "a radar chart whose value labels are Cambria 11: Excel takes nine units of "
    "10 where the count rule gives seven (one chart; the rule holds in the other 25 radar charts)",
    "radar_held_3": "a radar chart whose category axis is deleted: its web 1.37 points off the "
    "rule, as on both platforms, where radar_held_7 and 11, also deleted, are within half a point "
    "(cause not found)",
    "dates_held_19": "a stock chart whose value unit is 20 where the count rule gives 10, on both "
    "platforms (one chart; cause not found)",
    ("manual_17", "value_scale column"): "a plot placed by hand: Excel's unit is 20 where its "
    "outer box gives 10, as in 23 other such charts (cause not found)",
    **dict.fromkeys(
        ("manual_5", "manual_16", "manual_38", *(f"manual_more_{k}" for k in range(8, 16))),
        "a plot placed by offsets (factor mode): its size is the file's, its place from a base "
        "not found; not drawn, reported (drawing.chart)",
    ),
}
"""Cases whose layout is off by more than :data:`CLOSE`, and why."""
PLACED_LEGEND = (
    "a legend placed by hand: its box is Excel's, its entries inside it are not measured "
    "(chart.look)"
)
"""Why a case whose legend is placed by hand may have its entries off."""


NOT_DRAWN = {
    **dict.fromkeys(
        (f"dates_axis_bar_{k}" for k in ("daily", "daily_long", "monthly", "monthly_long",
                                         "yearly", "weekly_long")),
        "a date axis of a bar chart",
    ),
    "dates_axis_names_forced": "a date axis over no dates",
    "dates_axis_numbers_forced": "a date axis over no dates",
    "dates_axis_blank": "a date axis over cells that are not all dates",
    "dates_axis_bounds": "a date axis with bounds of its own",
    "dates_axis_bounds_line": "a date axis with bounds of its own",
}  # fmt: skip
"""Charts over dates that are not drawn (``drawing.chart``), and the reason reported."""


def _known(case: str, element: str) -> bool:
    if case in NOT_DRAWN:
        return element.startswith("not drawn")
    if case in KNOWN or (case, element) in KNOWN:
        return True
    from capture import charts

    placed = next((c.placed for c in charts.cases() if c.name == case), {})
    return element.startswith("legend entries") and "legend" in placed


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_layout_is_within_half_a_point_of_excel(platform):
    pytest.importorskip("openpyxl")
    pytest.importorskip("xlcraft")  # capture/charts.py names its cases with xlcraft's types
    path = CAPTURES[platform]
    if not path.exists():
        pytest.skip(f"no capture {path.name} for {platform} yet")
    drawn = layouts(platform)
    errors = compare(platform, read_capture(path), drawn)
    off = {(case, element) for element, found in errors.items() for case, e in found if e > CLOSE}
    # a chart over dates may be off only where sheetmosaic reports it
    off = {(c, e) for c, e in off if not (c.startswith("dates_") and drawn[c][1].get("reported"))}
    assert {x for x in off if not _known(*x)} == set()
    assert (
        sum(len(v) for v in errors.values()) > 1400
    )  # every chart, its points too (1,427 on the Mac)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_labels_too_deep_for_the_chart_are_reported(platform):
    """Every chart whose long labels Excel sets otherwise says so; those set as Excel's do not."""
    pytest.importorskip("openpyxl")
    pytest.importorskip("xlcraft")
    drawn, excel = layouts(platform), read_capture(CAPTURES[platform])
    off = set()
    for case in (c for c in drawn if c.startswith(("turned_", "ellipsis_"))):
        layout = drawn[case][1]
        ours, theirs = layout.get("plot"), excel[case]["plot.inside"]
        near = ours and max(abs(a - b) for a, b in zip(ours, theirs, strict=True)) <= CLOSE
        assert ("chart.labels" in layout["reported"]) == (not near), case
        if not near:
            off.add(case)
    assert len(off) == {"mac": 10, "windows": 18}[platform]
    assert "ellipsis_0" in off


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_few_charts_over_dates_are_reported(platform):
    """What is claimed is most of what was captured at random: 4 charts in 5."""
    pytest.importorskip("openpyxl")
    pytest.importorskip("xlcraft")
    drawn = {c: v for c, (_, v) in layouts(platform).items() if c.startswith("dates_")}
    assert {c for c, v in drawn.items() if not v} == set(NOT_DRAWN)
    random = [v for c, v in drawn.items() if c.removeprefix("dates_").isdigit()]
    assert len(random) == 150
    assert sum(not v["reported"] for v in random) >= 120
