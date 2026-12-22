"""A chart's gridlines and tick marks against Excel's windows (suite ``chart_lines``, §4.27).

``capture/chart_lines.py`` draws each role in a color of its own; each line's center, in points
from the chart's frame, is compared with the line of that color sheetmosaic draws.
"""

from __future__ import annotations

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
KNOWN: dict[str, str] = {}
"""Charts whose lines are elsewhere, and why."""


def read_capture(path: Path) -> dict[tuple[str, str], list[float]]:
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()
            if not line.startswith("#")][1:]  # fmt: skip
    return {(case, role): [float(v) for v in at.split(",") if v] for case, role, at in rows}


def ours(draw, case, roles) -> dict[str, list[float]]:
    """The centers of the lines sheetmosaic draws, by role."""
    found: dict[str, set[float]] = {}
    for part in draw.parts:
        if part.fill is not None or part.line is None or len(part.path) != 2:
            continue
        role = roles.get(part.line.paint.color.upper())
        if role is None:
            continue
        (_, (x0, y0)), (_, (x1, y1)) = part.path
        name, which = role.split("_")
        lying = abs(y1 - y0) < abs(x1 - x0)
        if which == "axis":
            if max(abs(y1 - y0), abs(x1 - x0)) > 10:
                continue  # the axis's own line
            which = "tick"
        found.setdefault(f"{name}_{which}", set()).add(round(y0 if lying else x0, 3))
    return {role: sorted(at) for role, at in found.items()}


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
            covered = mine.get("category_major", []) + mine.get("value_major", [])
            for (name, role), theirs in excel.items():
                if name != case.name:
                    continue
                at = mine.get(role, [])
                if role.endswith("minor"):  # one under a major line is not seen
                    at = [v for v in at if all(abs(v - c) > 0.4 for c in covered)]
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
    off = {k: v for k, v in found.items() if v > CLOSE and k[0] not in KNOWN}
    assert off == {}
    assert len(each) > 1000
    assert statistics.median(each) <= 0.25
