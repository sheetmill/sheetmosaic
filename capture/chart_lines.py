"""Capture where Excel draws a chart's gridlines and tick marks (ARCHITECTURE.md §4.27).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.chart_lines run
    uv run --group capture python -m capture.chart_lines read     # the saved captures again
    uv run --group capture python -m capture.chart_lines build FOLDER

Excel's object model gives no gridline's place, so each is measured in Excel's window at zoom
100. Six windows of twelve charts each (:data:`WINDOWS`), three across and four down, drawn over
cells whose place Excel gives. Each chart has no title and no legend, its series unseen (no fill
and no line), and its lines a color each (:data:`ROLES`): the category axis's major and minor
gridlines, the value axis's, and the category and value axes themselves, whose color their tick
marks take. ``settings`` and ``dates`` go through what a file may state (kinds, ``midCat``,
``tickMarkSkip``, units); the ``held`` windows are drawn at random, the last two after the rules
were corrected from the others.

Measured, in points from the chart frame's top-left corner (its border's center; in Excel for
Windows, which draws a line in the pixel its place falls in, a line's place is its pixel's
middle): the center of each gridline of each role along its axis, and of each tick mark just
outside the plot (found by its color where sheetmosaic's layout puts the plot's edge). The Windows
windows come from the capture job group ``chart_lines``
(``tests/captures/windows/chart_lines.tsv``); this module writes
``tests/captures/chart_lines.tsv``.
"""

from __future__ import annotations

import datetime as dt
import random
import sys
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "chart_lines"
OUTPUT = ROOT / "tests" / "captures" / "chart_lines.tsv"
WINDOWS = ("settings", "dates", "held_1", "held_2", "held_3", "held_4")
MARKERS = ("A1", "V52")
ZOOMS = (100,)
CONTROL = "U2"
"""A cell no chart covers."""
ROLES = {"category_major": "FF0000", "category_minor": "0000FF", "value_major": "00A000",
         "value_minor": "FF9900", "category_axis": "7F00FF", "value_axis": "009999"}  # fmt: skip
COLUMNS = ("case", "role", "at")
SIZE = (270, 160)
"""A chart's frame, in points."""
ACROSS = 3


@dataclass(frozen=True)
class Case:
    """One chart: its kind, its categories (texts or dates) and its axes' settings by name."""

    name: str
    kind: str
    categories: tuple[Any, ...]
    mid: bool = False
    shown: bool = True
    minor: bool = True
    skip: int | None = None
    major: tuple[float, str] | None = None
    small: tuple[float, str] | None = None
    value_unit: float | None = None
    top: int = 90


def _days(count: int, gap: int = 1, start: dt.date = dt.date(2024, 3, 11)) -> tuple[Any, ...]:
    return tuple(start + dt.timedelta(days=gap * k) for k in range(count))


def _months(count: int, gap: int = 1, start: dt.date = dt.date(2023, 5, 9)) -> tuple[Any, ...]:
    months = [start.year * 12 + start.month - 1 + gap * k for k in range(count)]
    return tuple(dt.date(m // 12, m % 12 + 1, start.day) for m in months)


def _texts(count: int) -> tuple[Any, ...]:
    return tuple(f"Q{k + 1}" for k in range(count))


def cases(window: str) -> list[Case]:
    """A window's twelve charts."""
    if window == "settings":
        return [
            Case("column", "column", _texts(4)),
            Case("line", "line", _texts(6)),
            Case("line_mid", "line", _texts(6), mid=True),
            Case("area", "area", _texts(5), mid=True),
            Case("area_between", "area", _texts(5)),
            Case("bar", "bar", _texts(4)),
            Case("bar_hidden", "bar", _texts(7), shown=False),
            Case("hidden", "column", _texts(5), shown=False),
            Case("skip_2", "column", _texts(9), skip=2),
            Case("skip_3_mid", "line", _texts(10), mid=True, skip=3),
            Case("crowded", "column", _texts(40)),
            Case("value_unit", "column", _texts(3), value_unit=30, top=85),
        ]
    if window == "dates":
        return [
            Case("days", "column", _days(8)),
            Case("days_mid", "line", _days(8), mid=True),
            Case("days_two", "column", _days(20)),
            Case("days_two_mid", "area", _days(21), mid=True),
            Case("weeks", "line", _days(80)),
            Case("months", "column", _months(7)),
            Case("months_mid", "line", _months(7), mid=True),
            Case("months_many", "column", _months(31)),
            Case("days_to_months", "line", _days(9, 27)),
            Case("stated", "column", _days(50), major=(10, "days"), small=(5, "days")),
            Case("stated_months", "line", _days(6, 40), major=(2, "months"), small=(1, "months")),
            Case("dates_hidden", "column", _days(12), shown=False),
        ]
    rnd = random.Random(20261229 + WINDOWS.index(window))
    skips = (None, None, 2, 4) if window in ("held_1", "held_2") else (None, 2, 3, 3, 5)
    out = []
    for k in range(12):
        kind = rnd.choice(("column", "line", "area", "bar") if k % 2 == 0
                          else ("column", "line", "area"))  # fmt: skip
        found: tuple[Any, ...]
        if k % 2 == 0:
            found = _texts(rnd.randint(2, 14))
        else:
            start = dt.date(rnd.randint(2005, 2024), rnd.randint(1, 12), rnd.randint(1, 28))
            found = rnd.choice((
                _days(rnd.randint(3, 60), 1, start), _days(rnd.randint(4, 14), 7, start),
                _months(rnd.randint(3, 30), 1, start), _months(rnd.randint(3, 12), 12, start),
            ))  # fmt: skip
        out.append(Case(f"{window}_{k}", kind, found, mid=kind != "bar" and rnd.random() < 0.4,
                        skip=rnd.choice(skips) if k % 2 == 0 else None,
                        shown=rnd.random() < 0.8, minor=rnd.random() < 0.7,
                        top=rnd.choice((9, 47, 90, 260, 3800))))  # fmt: skip
    return out


def _cell(k: int) -> str:
    """The cell the ``k``-th chart's corner is at."""
    return f"{'BHN'[k % ACROSS]}{2 + 12 * (k // ACROSS)}"


def _chart(case: Case, ws: Any, row: int) -> Any:
    from openpyxl.chart import AreaChart, BarChart, LineChart, Reference
    from openpyxl.chart.axis import ChartLines, DateAxis
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties

    def look(role: str) -> Any:
        return GraphicalProperties(ln=LineProperties(solidFill=ROLES[role], w=9525))

    n = len(case.categories)
    chart = {"column": BarChart, "bar": BarChart, "line": LineChart, "area": AreaChart}[case.kind]()
    if case.kind == "bar":
        chart.type = "bar"
    chart.add_data(Reference(ws, min_col=2, min_row=row, max_row=row + n - 1))
    chart.set_categories(Reference(ws, min_col=1, min_row=row, max_row=row + n - 1))
    dated = isinstance(case.categories[0], dt.date)
    if dated:
        chart.x_axis = DateAxis(crossAx=100, auto=True)
        chart.y_axis.crossAx = 500
    x, y = chart.x_axis, chart.y_axis
    x.delete = y.delete = not case.shown
    x.number_format = "d-mmm" if dated else "General"
    x.majorTickMark = y.majorTickMark = "out"
    x.minorTickMark = y.minorTickMark = "none"
    for axis, name in ((x, "category"), (y, "value")):
        axis.majorGridlines = ChartLines(spPr=look(f"{name}_major"))
        axis.minorGridlines = ChartLines(spPr=look(f"{name}_minor")) if case.minor else None
        axis.graphicalProperties = look(f"{name}_axis")
        axis.title = None
    y.crossBetween = "midCat" if case.mid else "between"
    if case.skip is not None:
        x.tickMarkSkip = case.skip
    if case.major is not None:
        x.majorUnit, x.majorTimeUnit = case.major
    if case.small is not None:
        x.minorUnit, x.minorTimeUnit = case.small
    if case.value_unit is not None:
        y.majorUnit = case.value_unit
    chart.legend = None
    series = chart.series[0]
    series.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    chart.width, chart.height = SIZE[0] / 72 * 2.54, SIZE[1] / 72 * 2.54
    return chart


def fill(window: str) -> Callable[[Any], list[str]]:
    def write(ws: Any) -> list[str]:
        data = ws.parent.create_sheet("data")
        row = 1
        for k, case in enumerate(cases(window)):
            for j, category in enumerate(case.categories):
                data.cell(row + j, 1, category)
                data.cell(row + j, 2, case.top if j == 1 else round(case.top * 0.4, 2))
            ws.add_chart(_chart(case, data, row), _cell(k))
            row += len(case.categories) + 1
        return measured()

    return write


def measured() -> list[str]:
    """The cells whose place is read: the charts' corners and the control cell."""
    return [*(_cell(k) for k in range(12)), CONTROL]


def build(folder: Path) -> list[Path]:
    """The workbooks ``chart_lines_<window>.xlsx`` in ``folder``."""
    import openpyxl

    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"chart_lines_{window}.xlsx"
        wb.save(path)
        paths.append(path)
    return paths


def layouts(window: str, platform: str) -> list[Any]:
    """sheetmosaic's drawing of each chart of a window (``None``: not drawn), in order."""
    import tempfile

    import openpyxl

    import sheetmosaic

    with tempfile.TemporaryDirectory() as tmp:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = Path(tmp) / "lines.xlsx"
        wb.save(path)
        with sheetmosaic.open(path, platform=platform) as book:
            sheet = book.sheet(book.sheet_names[0])
            drawn = {d.chart.anchor.from_: d for d in sheet.layout("excel").charts}
            return [drawn.get(c.anchor.from_) for c in sheet.charts]


def _centers(counts: list[int], least: float) -> list[float]:
    """The centers of the runs of ``counts`` at least ``least``."""
    out, start = [], None
    for k, count in enumerate([*counts, 0]):
        if count >= least and start is None:
            start = k
        elif count < least and start is not None:
            out.append((start + k) / 2)
            start = None
    return out


def _frame(cap: Any, cell: str) -> tuple[float, float, float]:
    """The chart frame's left and top edges in the picture and its pixels a point.

    The edges are the centers of its border's lines, gray and at most two pixels thick, within a
    few pixels of the cell's corner; the scale is the border's own, left to right.
    """
    left, top = round(cap.edge(cell, "left")), round(cap.edge(cell, "top"))
    scale = cap.grid.scale_x or cap.grid.scale
    along = [round(k * scale) for k in range(20, 140, 10)]

    def gray(x: int, y: int) -> bool:
        pixel = cap.image.pixel(x, y)[:3]
        return max(pixel) - min(pixel) < 12 and max(pixel) < 190

    across = [sum(gray(left + d, top + a) for a in along) for d in range(-6, 7)]
    down = [sum(gray(left + a, top + d) for a in along) for d in range(-6, 7)]
    least = 0.8 * len(along)
    x, y = _centers(across, least), _centers(down, least)
    if len(x) != 1 or len(y) != 1:
        raise RuntimeError(f"{cell}: no chart border found")
    wide = round(SIZE[0] * scale)
    far = _centers([sum(gray(left + wide + d, top + a) for a in along) for d in range(-6, 7)],
                   least)  # fmt: skip
    if len(far) != 1:
        raise RuntimeError(f"{cell}: no chart border found at the right")
    return left - 6 + x[0], top - 6 + y[0], (wide + far[0] - x[0]) / SIZE[0]


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Each chart's records: a role and the centers of its lines, in points from its frame."""
    from capture.sparklines import roles

    rgb = {role: tuple(int(c[k : k + 2], 16) for k in (0, 2, 4)) for role, c in ROLES.items()}
    role_of = roles(rgb)
    # Excel for Windows draws a line in the pixel its place falls in (every line of the suite), so
    # a line there is taken half a pixel past its border's, which stands on a whole pixel
    half = 0.5 if cap.platform == "windows" else 0.0
    records = []
    drawn = layouts(window, cap.platform)
    for k, case in enumerate(cases(window)):
        left, top, scale = _frame(cap, _cell(k))
        wide, high = round(SIZE[0] * scale), round(SIZE[1] * scale)
        x0, y0 = round(left), round(top)
        seen = [[role_of(cap.image.pixel(x0 + x, y0 + y)) for x in range(wide)]
                for y in range(high)]  # fmt: skip
        across, down = ("value", "category") if case.kind == "bar" else ("category", "value")

        def add(name: str, role: str, counts: list[int], least: float, edge: float,
                scale: float = scale) -> None:  # fmt: skip
            at = [f"{round((c + edge + half) / scale, 3):g}" for c in _centers(counts, least)]
            records.append({"case": name, "role": role, "at": ",".join(at)})

        for part in ("major", "minor"):
            role = f"{across}_{part}"
            add(case.name, role, [sum(row[x] == role for row in seen) for x in range(wide)],
                0.35 * high, x0 - left)  # fmt: skip
            role = f"{down}_{part}"
            add(case.name, role, [sum(v == role for v in row) for row in seen], 0.35 * wide,
                y0 - top)  # fmt: skip
        draw = drawn[k]
        if draw is None or not case.shown:
            continue
        pl, pt, _, ph = draw._layout["plot"]
        for role, axis_across in ((f"{across}_axis", True), (f"{down}_axis", False)):
            # 1.5 points outside the plot: past the axis's own line, within its tick marks
            if axis_across:
                y = round((4 + pt + ph + 1.5) * scale + top) - y0
                counts = [int(role in (seen[y][x], seen[y + 1][x])) for x in range(wide)]
                add(case.name, f"{across}_tick", counts, 1, x0 - left)
            else:
                x = round((4 + pl - 1.5) * scale + left) - x0
                counts = [int(role in (row[x], row[x - 1])) for row in seen]
                add(case.name, f"{down}_tick", counts, 1, y0 - top)
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=measured(), out=BUILD_DIR / window, markers=MARKERS,
                zooms=ZOOMS, name=f"chart_lines_{window}")  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``chart_lines.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [
        r for window in WINDOWS for cap in load(BUILD_DIR / window) for r in measure(cap, window)
    ]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: chart_lines\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        print(f"{len(build(args.folder))} workbooks in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
