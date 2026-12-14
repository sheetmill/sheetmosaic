"""Capture how Excel draws slicers, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.slicers run
    uv run --group capture python -m capture.slicers read      # the saved captures again
    uv run --group capture python -m capture.slicers build PATH  # the workbooks only

Each slicer shows the City field of a pivot table of its own (``pivot_styles``' source), the
tables on a sheet of their own (``Pivots``), so that the sheet captured holds the slicers alone,
absolutely placed in boxes of ``BOX`` points, ``ACROSS`` to a row. Its slicer cache holds one item
in each state a slicer style draws (``STATES``): Boston chosen, Miami not, Denver chosen without
data, Seattle not chosen and without data. Windows:

- ``styles``: Excel's fourteen built-in slicer styles (``STYLES``), one column of buttons;
- ``columns``: SlicerStyleLight1 and SlicerStyleDark2 in one, two and three columns.

Each slicer's region, its box and ``MARGIN`` points around it, is kept whole: every row of device
pixels as ``RRGGBB``, run-length encoded, with the box's corner in the region's device pixels
from the gridlines nearest it on screen, as ``preset_shapes`` measures its shapes. ``read`` writes
``tests/captures/slicers.tsv.gz``.
"""

from __future__ import annotations

import gzip
import io
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli, pivot_styles, preset_shapes

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "slicers"
OUTPUT = ROOT / "tests" / "captures" / "slicers.tsv.gz"
ZOOMS = (100,)
MARKERS = preset_shapes.MARKERS
EMU = 12700
BOX = (144.0, 180.0)
STEP = (160.0, 200.0)
ORIGIN = (20.0, 20.0)
ACROSS = 7
MARGIN = 6.0
STYLES = (
    *(f"SlicerStyleLight{k}" for k in range(1, 7)),
    "SlicerStyleOther1",
    "SlicerStyleOther2",
    *(f"SlicerStyleDark{k}" for k in range(1, 7)),
)
"""Excel's built-in slicer styles, as its gallery orders them."""
STATES = {"Boston": (True, False), "Miami": (False, False), "Denver": (True, True),
          "Seattle": (False, True)}  # fmt: skip
"""Each item's state as the cache stores it: (chosen, without data)."""
WINDOWS: dict[str, tuple[tuple[str, int], ...]] = {
    "styles": tuple((style, 1) for style in STYLES),
    "columns": tuple(
        (style, columns)
        for style in ("SlicerStyleLight1", "SlicerStyleDark2")
        for columns in (1, 2, 3)
    ),
}
"""Each window's slicers: (style, columns of buttons)."""
COLUMNS = ("window", "slicer", "style", "columns", "left", "top", "box_x", "box_y", "scale_x",
           "scale_y", "row", "rgb")  # fmt: skip


def place(k: int) -> tuple[float, float]:
    """The ``k``-th box's corner in points from A1's corner."""
    return ORIGIN[0] + STEP[0] * (k % ACROSS), ORIGIN[1] + STEP[1] * (k // ACROSS)


def fill(window: str) -> Any:
    def write(ws: Any) -> list[str]:
        data = ws.parent.create_sheet("Data")
        for record in pivot_styles.SOURCE:
            data.append(list(record))
        ws.parent.create_sheet("Pivots")
        return ["A1", *preset_shapes.measured()]

    return write


def _refresh() -> Any:
    import xlio
    import xlio.edit
    from xlrecalc import pivot

    names = pivot_styles.SOURCE[0]
    source = {n: [r[k] for r in pivot_styles.SOURCE[1:]] for k, n in enumerate(names)}
    result = pivot.compute(source, rows=["City"], values=[("Amount", "sum")], order="build",
                           platform="windows")  # fmt: skip

    def lines(found: Any) -> list[Any]:
        return [
            xlio.PivotLine(
                {"item": "data", "grand": "grand"}.get(line.kind) or "default",
                0,
                tuple(xlio.ALL_ITEMS if m == pivot.ALL_ITEMS else m for m in line.members),
            )
            for line in found
        ]

    return xlio.edit.PivotRefresh(
        source=source,
        items={n: [xlio.PivotItem("data", i.shared, i.value, missing=i.missing) for i in items]
               for n, items in result.items.items()},
        shared_items=dict(result.shared_items), row_lines=lines(result.row_lines),
        column_lines=lines(result.column_lines),
        values=dict(result.values), refreshed_by=None,
    )  # fmt: skip


def postprocess(window: str, items: Any = None) -> Any:
    """Each slicer of ``window`` (or of ``items``, its (style, ...) tuples) added to the
    built workbook."""

    def edit(path: Path) -> None:
        import xlio
        import xlio.edit

        refresh = _refresh()
        slicers = items if items is not None else WINDOWS[window]
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(path.read_bytes()), platform="windows") as package:
            sheet = package.sheet("Pivots")
            for k in range(len(slicers)):
                sheet.add_pivot_table(
                    f"Data!A1:D{len(pivot_styles.SOURCE)}", refresh, row=2, column=1 + 3 * k,
                    rows=["City"], values=[("Amount", "sum")], name=f"P{k + 1}",
                    autofit_columns=False,
                )  # fmt: skip
            package.save_to(out)
        out2 = io.BytesIO()
        with xlio.edit.open(io.BytesIO(out.getvalue()), platform="windows") as package:
            sheet = package.sheet("Sheet")
            for k, (style, columns) in enumerate(slicers):
                x, y = place(k)
                pos = (round(x * EMU), round(y * EMU))
                ext = (round(BOX[0] * EMU), round(BOX[1] * EMU))
                box = xlio.edit.DrawingBox(xlio.Anchor("absolute", pos=pos, ext=ext), *pos, *ext)
                sheet.add_slicer(
                    "City", [("Pivots", f"P{k + 1}")], {("Pivots", f"P{k + 1}"): refresh},
                    box=box, name=f"S{k + 1}", caption=f"City {k + 1}", column_count=columns,
                    style=style,
                )  # fmt: skip
            package.save_to(out2)
        path.write_bytes(_states(out2.getvalue()))

    return edit


def _states(data: bytes) -> bytes:
    """Each slicer cache's items in ``STATES``: chosen (``s``), without data (``nd``)."""
    shared = [r[1] for r in pivot_styles.SOURCE[1:]]
    order = list(dict.fromkeys(shared))  # the pivot cache's shared items, as the source has them

    def item(match: re.Match[str]) -> str:
        city = order[int(match.group(1))]
        chosen, empty = STATES[city]
        return f'<i x="{match.group(1)}"' + (' s="1"' if chosen else "") + (
            ' nd="1"' if empty else "") + "/>"  # fmt: skip

    source = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            part = source.read(info.filename)
            if info.filename.startswith("xl/slicerCaches/"):
                text = re.sub(r'<i x="(\d+)"[^/]*/>', item, part.decode())
                part = text.encode()
            target.writestr(info, part)
    return out.getvalue()


def build(folder: Path) -> list[Path]:
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"slicers_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str, items: Any = None) -> list[dict[str, str]]:
    """Each slicer's region, a record a row of device pixels as ``RRGGBB`` runs."""
    columns, rows = preset_shapes._lines(cap)
    scale = cap.grid.scale_x or cap.grid.scale
    scale_y = getattr(cap.grid, "scale_y", None) or scale
    records = []
    for k, (style, count) in enumerate(items if items is not None else WINDOWS[window]):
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
                "window": window, "slicer": f"S{k + 1}", "style": style, "columns": str(count),
                "left": str(px0), "top": str(py0), **box, "row": str(row - py0),
                "rgb": preset_shapes._runs(colors),
            })  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=["A1", *preset_shapes.measured()], out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"slicers_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``slicers.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / next(iter(WINDOWS)))
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: slicers\n" + "\t".join(COLUMNS) + "\n")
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
