"""Measure the text in Excel's window pictures of the ``charts`` suite (no Excel driven).

    uv run --group capture python -m capture.chart_ink measure

Reads the pictures the capture job ``charts`` saves (``capture/build/charts/windows/<case>.png``,
Excel for Windows at zoom 100: 4/3 pixels a point) and writes
``tests/captures/windows/chart_ink.tsv``: for each line of chart text, the box of Excel's ink in
points from the chart frame's top-left corner, its bottom edge at half coverage (sub-pixel), and
the bottom of its last character alone (a category label's digit, which sits on the baseline in
every face measured). Ink is a pixel whose channels are all under 175 and within 45 of each
other (text in its gray, not a series' color or a gridline).

Which text to look for, and roughly where, comes from sheetmosaic's layout of the same chart: a
search box round it, wide enough for the layout to be several points off. A radar chart's labels
are searched round the web's vertices and its first spoke instead, as the layout's place for
them is what is being measured. A label whose box is not found is left out. The pictures stay in
``capture/build/``, which is not committed: the measurements are.
"""

from __future__ import annotations

import math
import sys
from pathlib import Path
from typing import Any

from capture import charts, cli

K = 4 / 3
"""Pixels a point in the windows (96 dpi at zoom 100)."""
OUTPUT = charts.ROOT / "tests" / "captures" / "windows" / "chart_ink.tsv"
COLUMNS = ("case", "text", "role", "face", "size", "spoke", "left", "right", "top", "bottom",
           "bottom_half", "last_bottom")  # fmt: skip


class _Picture:
    def __init__(self, path: Path) -> None:
        from capture.screen.png import read

        self.image = read(path)
        self.fx, self.fy = self._frame()

    def gray(self, x: int, y: int) -> float:
        return sum(self.image.pixel(x, y)[:3]) / 3

    def ink(self, x: int, y: int) -> bool:
        if not (0 <= x < self.image.width and 0 <= y < self.image.height):
            return False
        p = self.image.pixel(x, y)[:3]
        return max(p) < 175 and max(p) - min(p) < 45

    def _frame(self) -> tuple[int, int]:
        """The chart frame's left and top pixel.

        Its left is the first long vertical line of border gray (205 to 225) with no sheet
        gridline in the 70 pixels after it (the chart covers them); its top, likewise, the first
        long horizontal one with no row's line in the 25 pixels under it.
        """

        def border(v: float) -> bool:
            return 205 <= v <= 225

        def line(x: int) -> bool:
            return sum(border(self.gray(x, y)) for y in range(290, 450)) > 140

        fx = next(
            x for x in range(150, 600) if line(x) and not any(map(line, range(x + 2, x + 70)))
        )

        def row(y: int) -> bool:
            return sum(border(self.gray(x, y)) for x in range(fx + 5, fx + 300)) > 250

        fy = next(y for y in range(240, 400) if row(y) and not any(map(row, range(y + 2, y + 25))))
        return fx, fy

    def box(self, left: float, top: float, right: float, bottom: float) -> list[float] | None:
        """Ink in a search box (points from the frame): left, right, top, bottom, the bottom at
        half coverage, and the bottom of the rightmost fifth's ink (the last character)."""
        xs = range(int(self.fx + left * K), int(self.fx + right * K))
        ys = range(int(self.fy + top * K), int(self.fy + bottom * K))
        pts = [(x, y) for y in ys for x in xs if self.ink(x, y)]
        if not pts:
            return None
        x0, x1 = min(p[0] for p in pts), max(p[0] for p in pts) + 1
        y0, y1 = min(p[1] for p in pts), max(p[1] for p in pts) + 1

        def half(points: list[tuple[int, int]]) -> float:
            if not points:
                return math.nan
            rows: dict[int, float] = {}
            for x, y in points:
                rows[y] = rows.get(y, 0.0) + 255 - self.gray(x, y)
            peak = max(rows.values())
            if peak <= 0:
                return math.nan
            last = max(y for y, v in rows.items() if v > 0.25 * peak)
            return last + min(rows.get(last, 0.0) / peak, 1.0)

        tail = [p for p in pts if p[0] >= x0 + 0.78 * (x1 - x0)]
        return [(x0 - self.fx) / K, (x1 - self.fx) / K, (y0 - self.fy) / K, (y1 - self.fy) / K,
                (half(pts) - self.fy) / K, (half(tail) - self.fy) / K]  # fmt: skip


def _rows(case: str, path: Path, workbook: Path, sheet: str) -> list[tuple[Any, ...]]:
    import sheetmosaic

    picture = _Picture(path)
    with sheetmosaic.open(workbook, platform="windows") as book:
        found = book.sheet(sheet)
        drawn = found.layout("excel").charts
        chart = found.charts[0]
    if not drawn:  # not a chart sheetmosaic draws: no layout says where its text is
        return []
    draw = drawn[0]
    out: list[tuple[Any, ...]] = []

    def add(text: str, role: str, font: Any, spoke: float | str, ink: list[float] | None) -> None:
        if ink is not None:
            out.append((case, text, role, font.name, font.size, spoke, *(round(v, 3) for v in ink)))

    if chart.kind == "radar":
        left, top, side, _ = draw._layout["plot"]  # type: ignore[misc]
        cx, cy, radius = 4 + left + side / 2, 4 + top + side / 2, side / 2
        cats = list(chart.categories)
        for line in draw.text:
            if line.text in cats and not line.angle:
                j = cats.index(line.text)
                a = 2 * math.pi * j / len(cats)
                vx, vy = cx + radius * math.sin(a), cy - radius * math.cos(a)
                if j == 0:  # above the top vertex, clear of the top value label beside the spoke
                    half, size = line.width / 2 + 8, line.font.size
                    box = (vx - half, vy - 3.5 - 1.6 * size, vx + half, vy - 3.5)
                else:
                    box = (vx - 30 if math.sin(a) < 0.2 else vx - 12, vy - 25,
                           vx + 30 if math.sin(a) > -0.2 else vx + 12, vy + 25)  # fmt: skip
                add(line.text, "radar_category", line.font, round(math.degrees(a), 3),
                    picture.box(*box))  # fmt: skip
            elif line.anchor == "end" and line.text[:1].isdigit():  # value labels up the spoke
                size = line.font.size
                add(line.text, "radar_value", line.font, "",
                    picture.box(cx - 12 * size, line.y - 1.3 * size, cx - 0.3,
                                line.y + 0.4 * size))  # fmt: skip
        return out
    for line in draw.text:
        if line.angle:
            continue
        x0 = {"start": line.x, "middle": line.x - line.width / 2, "end": line.x - line.width}[
            line.anchor
        ]
        size = line.font.size
        role = {"end": "value", "middle": "category"}.get(line.anchor, "legend")
        dated = chart._dates is not None and line.anchor == "middle" and line.y > draw.height / 2
        if (line.text in chart.categories or dated) and line.anchor == "middle":
            role = "category"
        elif line.anchor == "middle" and line.y < 4 + 2 * size:
            role = "title"
        add(line.text, role, line.font, "",
            picture.box(x0 - 0.4 * size, line.y - 1.2 * size, x0 + line.width + 0.4 * size,
                        line.y + 0.5 * size))  # fmt: skip
    return out


def measure(output: Path = OUTPUT) -> None:
    """Every picture of the pictured cases into ``output``."""
    folder = charts.BUILD_DIR / "windows"
    where = {case.name: (name, f"c{k}") for name, part in charts.workbooks()
             for k, case in enumerate(part)}  # fmt: skip
    rows: list[tuple[Any, ...]] = []
    missing: list[str] = []
    skipped: list[str] = []
    for case in charts.PICTURES:
        path = folder / f"{case}.png"
        if not path.exists():
            missing.append(case)
            continue
        name, sheet = where[case]
        try:
            rows.extend(_rows(case, path, charts.FILES / name, sheet))
        except StopIteration:  # no frame of the default look (openpyxl's charts: a dark border)
            skipped.append(case)
    if missing:
        raise SystemExit(f"no picture for {', '.join(missing)}: read the capture job first")
    with open(output, "w", encoding="utf-8") as out:
        out.write("# platform: windows\n")
        # the pictures are the last job's (each run of the job group captures every picture)
        job = charts.ROOT / "tests" / "captures" / "windows" / "charts.tsv"
        for line in job.read_text(encoding="utf-8").splitlines():
            if line.startswith(("# excel_build: ", "# job: ", "# job_id: ", "# job_header: ")):
                out.write(line + "\n")
        if skipped:
            out.write(f"# frame not found, not measured: {', '.join(skipped)}\n")
        out.write("# method: Excel's window pictures of the suite charts, measured by "
                  "capture/chart_ink.py; points from the chart frame's top-left\n")  # fmt: skip
        out.write("\t".join(COLUMNS) + "\n")
        for row in rows:
            out.write("\t".join(str(v) for v in row) + "\n")
    print(f"{len(rows)} lines of text written to {output}")


def main(argv: list[str]) -> int:
    cli.parse(argv, __doc__, {"measure": ()})
    measure()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
