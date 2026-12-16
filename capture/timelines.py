"""Capture how Excel draws timelines, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.timelines run
    uv run --group capture python -m capture.timelines read      # the saved captures again
    uv run --group capture python -m capture.timelines build PATH  # the workbooks only

Each timeline shows the Date field of a pivot table of its own (``SOURCE``: 32 dates from
2025-01-01, 17 days apart), the tables on a sheet of their own (``Pivots``), so that the sheet
captured holds the timelines alone, absolutely placed in boxes of ``BOX`` points (Excel's own
size), ``ACROSS`` to a row. Its cache holds a selection (``SELECTION``, from March to June 2025)
as Excel writes one. Windows:

- ``styles``: Excel's twelve built-in timeline styles (``STYLES``), showing months;
- ``levels``: TimeSlicerStyleLight1 and TimeSlicerStyleDark2 showing years, quarters, months
  and days.

Each timeline's region, its box and ``MARGIN`` points around it, is kept whole as ``slicers``
keeps a slicer's. ``read`` writes ``tests/captures/timelines.tsv.gz``.
"""

from __future__ import annotations

import datetime as dt
import gzip
import io
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli, preset_shapes

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "timelines"
OUTPUT = ROOT / "tests" / "captures" / "timelines.tsv.gz"
ZOOMS = (100,)
MARKERS = preset_shapes.MARKERS
EMU = 12700
BOX = (262.5, 108.0)
STEP = (280.0, 130.0)
ORIGIN = (20.0, 20.0)
ACROSS = 4
MARGIN = 6.0
DATES = tuple(dt.datetime(2025, 1, 1) + dt.timedelta(days=17 * k) for k in range(32))
SOURCE = (("Date", "Amount"), *((d, k + 1) for k, d in enumerate(DATES)))
SELECTION = (dt.datetime(2025, 3, 1), dt.datetime(2025, 6, 30))
STYLES = (
    *(f"TimeSlicerStyleLight{k}" for k in range(1, 7)),
    *(f"TimeSlicerStyleDark{k}" for k in range(1, 7)),
)
"""Excel's built-in timeline styles, as its gallery orders them."""
WINDOWS: dict[str, tuple[tuple[str, int], ...]] = {
    "styles": tuple((style, 2) for style in STYLES),
    "levels": tuple(
        (style, level)
        for style in ("TimeSlicerStyleLight1", "TimeSlicerStyleDark2")
        for level in range(4)
    ),
}
"""Each window's timelines: (style, level: 0 years, 1 quarters, 2 months, 3 days)."""
COLUMNS = ("window", "timeline", "style", "level", "left", "top", "box_x", "box_y", "scale_x",
           "scale_y", "row", "rgb")  # fmt: skip


def place(k: int) -> tuple[float, float]:
    """The ``k``-th box's corner in points from A1's corner."""
    return ORIGIN[0] + STEP[0] * (k % ACROSS), ORIGIN[1] + STEP[1] * (k // ACROSS)


def fill(window: str) -> Any:
    def write(ws: Any) -> list[str]:
        data = ws.parent.create_sheet("Data")
        for record in SOURCE:
            data.append(list(record))
        ws.parent.create_sheet("Pivots")
        return ["A1", *preset_shapes.measured()]

    return write


def _refresh(first: Any = None) -> tuple[Any, Any]:
    """A table's build, and with ``first`` its refresh with the timeline's field off its axes."""
    import xlio
    import xlio.edit
    from xlrecalc import pivot

    source = {n: [r[k] for r in SOURCE[1:]] for k, n in enumerate(SOURCE[0])}
    if first is None:
        result = pivot.compute(source, rows=["Amount"], values=[("Amount", "sum")],
                               order="build", platform="windows")  # fmt: skip
    else:
        result = pivot.compute(source, rows=["Amount"], values=[("Amount", "sum")],
                               items={**first.items, "Date": []},
                               shared_items=first.shared_items, platform="windows")  # fmt: skip

    def lines(found: Any) -> list[Any]:
        return [
            xlio.PivotLine(
                {"item": "data", "grand": "grand"}.get(line.kind) or "default",
                0,
                tuple(xlio.ALL_ITEMS if m == pivot.ALL_ITEMS else m for m in line.members),
            )
            for line in found
        ]

    refresh = xlio.edit.PivotRefresh(
        source=source,
        items={n: [xlio.PivotItem("data", i.shared, i.value, missing=i.missing) for i in items]
               for n, items in result.items.items()},
        shared_items=dict(result.shared_items), row_lines=lines(result.row_lines),
        column_lines=lines(result.column_lines), values=dict(result.values), refreshed_by=None,
    )  # fmt: skip
    return result, refresh


def postprocess(window: str, items: Any = None) -> Any:
    """Each timeline of ``window`` (or of ``items``, its (style, ...) tuples) added to the
    built workbook."""

    def edit(path: Path) -> None:
        import xlio
        import xlio.edit

        first, built = _refresh()
        _, refresh = _refresh(first)
        timelines = items if items is not None else WINDOWS[window]
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(path.read_bytes()), platform="windows") as package:
            sheet = package.sheet("Pivots")
            for k in range(len(timelines)):
                sheet.add_pivot_table(
                    f"Data!A1:B{len(SOURCE)}", built, row=2, column=1 + 3 * k, rows=["Amount"],
                    values=[("Amount", "sum")], name=f"P{k + 1}", autofit_columns=False,
                )  # fmt: skip
            package.save_to(out)
        out2 = io.BytesIO()
        with xlio.edit.open(io.BytesIO(out.getvalue()), platform="windows") as package:
            sheet = package.sheet("Sheet")
            for k, (style, level) in enumerate(timelines):
                x, y = place(k)
                pos = (round(x * EMU), round(y * EMU))
                ext = (round(BOX[0] * EMU), round(BOX[1] * EMU))
                box = xlio.edit.DrawingBox(xlio.Anchor("absolute", pos=pos, ext=ext), *pos, *ext)
                sheet.add_timeline(
                    "Date", [("Pivots", f"P{k + 1}")], {("Pivots", f"P{k + 1}"): refresh},
                    box=box, name=f"T{k + 1}", caption=f"Date {k + 1}", level=level, style=style,
                )  # fmt: skip
            package.save_to(out2)
        path.write_bytes(_selected(out2.getvalue()))

    return edit


def _selected(data: bytes) -> bytes:
    """Each timeline cache with ``SELECTION`` chosen, as Excel writes a choice."""
    start, end = (d.strftime("%Y-%m-%dT%H:%M:%S") for d in SELECTION)
    choice = f'<selection startDate="{start}" endDate="{end}"/>'
    source = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            part = source.read(info.filename)
            if info.filename.startswith("xl/timelineCaches/"):
                text = part.decode().replace('filterType="unknown"', 'filterType="dateBetween"')
                text, n = re.subn(r"(<state [^>]*>)", r"\1" + choice, text, count=1)
                assert n == 1, info.filename
                part = text.encode()
            target.writestr(info, part)
    return out.getvalue()


def build(folder: Path) -> list[Path]:
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"timelines_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str, items: Any = None) -> list[dict[str, str]]:
    """Each timeline's region, a record a row of device pixels as ``RRGGBB`` runs."""
    columns, rows = preset_shapes._lines(cap)
    scale = cap.grid.scale_x or cap.grid.scale
    scale_y = getattr(cap.grid, "scale_y", None) or scale
    records = []
    for k, (style, level) in enumerate(items if items is not None else WINDOWS[window]):
        x, y = place(k)
        cx = preset_shapes._corner(columns, x, scale)
        cy = preset_shapes._corner(rows, y, scale_y)
        px0, py0 = round(cx - MARGIN * scale), round(cy - MARGIN * scale_y)
        px1 = round(cx + (BOX[0] + MARGIN) * scale)
        py1 = round(cy + (BOX[1] + MARGIN) * scale_y)
        box = {"box_x": f"{cx - px0:.3f}", "box_y": f"{cy - py0:.3f}",
               "scale_x": f"{scale:.5f}", "scale_y": f"{scale_y:.5f}"}  # fmt: skip
        for row in range(py0, py1):
            colors = [preset_shapes._hex(cap.image.pixel(c, row)) for c in range(px0, px1)]
            records.append({
                "window": window, "timeline": f"T{k + 1}", "style": style, "level": str(level),
                "left": str(px0), "top": str(py0), **box, "row": str(row - py0),
                "rgb": preset_shapes._runs(colors),
            })  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=["A1", *preset_shapes.measured()], out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"timelines_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``timelines.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / next(iter(WINDOWS)))
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: timelines\n" + "\t".join(COLUMNS) + "\n")
    lines += ["\t".join(r.get(c, "") for c in COLUMNS) + "\n" for r in records]
    with open(OUTPUT, "wb") as raw, gzip.GzipFile(fileobj=raw, mode="wb", mtime=0) as out:
        out.write("".join(lines).encode("utf-8"))
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        paths = build(args.folder)
        print(f"{len(paths)} workbooks in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
