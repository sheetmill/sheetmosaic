"""A chart's gridlines and tick marks against Excel's windows (suite ``chart_lines``, §4.27).

``capture/chart_lines.py`` draws each role in a color of its own; each line's center, in points
from the chart's frame, is compared with the line of that color sheetmosaic draws.
"""

from __future__ import annotations

import math
import statistics
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = {
    "mac": ROOT / "tests" / "captures" / "chart_lines.tsv",
    "windows": ROOT / "tests" / "captures" / "windows" / "chart_lines.tsv",
}
CLOSE = 0.5
"""Points."""
MID_COLUMNS = (
    "columns with the categories at the plot's edges (midCat): Excel puts their marks there, "
    "sheetmosaic between, and reports the chart (chart.look)"
)
KNOWN: dict[str | tuple[str, str], str] = {
    "crowded": "category labels Excel skips: the plot placed approximately (chart.labels)",
    "months_many": "labels Excel turns 90 degrees where 45 just fits (chart.labels)",
    ("days_to_months", "category_minor"): "a line a point: the window's pixels run together",
}
"""Charts whose lines are elsewhere, and why."""


def read_capture(path: Path) -> dict[tuple[str, str], list[float]]:
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()
            if not line.startswith("#")][1:]  # fmt: skip
    return {(case, role): [float(v) for v in at.split(",") if v] for case, role, at in rows}


def ours(draw, case, roles) -> dict[str, list[float]]:
    """The centers of the lines sheetmosaic draws, by role, those seen in a window.

    A gridline under an axis's own line, or a minor one under a major one, is not seen.
    """
    found: dict[str, set[float]] = {}
    lying_of: dict[str, bool] = {}
    axes: dict[bool, set[float]] = {True: set(), False: set()}
    for part in draw.parts:
        if part.fill is not None or part.line is None or len(part.path) != 2:
            continue
        role = roles.get(part.line.paint.color.upper())
        if role is None:
            continue
        (_, (x0, y0)), (_, (x1, y1)) = part.path
        name, which = role.split("_")
        lying = abs(y1 - y0) < abs(x1 - x0)
        at = round(y0 if lying else x0, 3)
        if which == "axis":
            if max(abs(y1 - y0), abs(x1 - x0)) > 10:
                axes[lying].add(at)  # the axis's own line
                continue
            which = "tick"
        found.setdefault(f"{name}_{which}", set()).add(at)
        lying_of[f"{name}_{which}"] = lying
    out = {}
    for role, places in found.items():
        name, which = role.split("_")
        over = set() if which == "tick" else set(axes[lying_of[role]])
        if which == "minor":
            over |= found.get(f"{name}_major", set())
        out[role] = sorted(v for v in places if all(abs(v - c) > 0.6 for c in over))
    return out


def differences(platform):
    """(case, role) and the farthest line's distance, infinity where the count differs."""
    chart_lines = pytest.importorskip("capture.chart_lines")
    excel = read_capture(CAPTURES[platform])
    roles = {color: role for role, color in chart_lines.ROLES.items()}
    out, all_of = {}, []
    for window in chart_lines.WINDOWS:
        for case, draw in zip(
            chart_lines.cases(window), chart_lines.layouts(window, platform), strict=True
        ):
            mine = ours(draw, case, roles)
            for (name, role), theirs in excel.items():
                if name != case.name:
                    continue
                at = mine.get(role, [])
                same = len(at) == len(theirs)
                each = [abs(a - b) for a, b in zip(at, theirs, strict=True)] if same else []
                all_of += each
                out[case.name, role] = max(each, default=0.0) if same else float("inf")
    return out, all_of


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_gridlines_and_tick_marks_are_where_excel_draws_them(platform):
    pytest.importorskip("openpyxl")
    if not CAPTURES[platform].exists():
        pytest.skip(f"no capture for {platform} yet")
    found, each = differences(platform)
    from capture import chart_lines

    every = [c for w in chart_lines.WINDOWS for c in chart_lines.cases(w)]
    known = KNOWN | {c.name: MID_COLUMNS for c in every if c.mid and c.kind == "column"}
    off = {k: v for k, v in found.items() if v > CLOSE and k[0] not in known and k not in known}
    assert off == {}
    assert len(each) > 1000
    assert statistics.median(each) <= 0.25


def test_each_line_is_in_the_pixel_excel_for_windows_draws_it_in():
    """A line's place, rounded down to a pixel (0.75 points), is Excel's pixel: every one."""
    pytest.importorskip("openpyxl")
    chart_lines = pytest.importorskip("capture.chart_lines")
    if not CAPTURES["windows"].exists():
        pytest.skip("no capture for windows yet")
    excel = read_capture(CAPTURES["windows"])
    roles = {color: role for role, color in chart_lines.ROLES.items()}
    lines, off = 0, []
    for window in chart_lines.WINDOWS:
        for case, draw in zip(
            chart_lines.cases(window), chart_lines.layouts(window, "windows"), strict=True
        ):
            if case.name in KNOWN or (case.mid and case.kind == "column"):
                continue
            for role, places in ours(draw, case, roles).items():
                if (case.name, role) in KNOWN:
                    continue
                theirs = [math.floor(v * 4 / 3) for v in excel[case.name, role]]
                lines += len(places)
                if [math.floor(v * 4 / 3) for v in places] != theirs:
                    off.append((case.name, role))
    assert off == []
    assert lines > 3000
