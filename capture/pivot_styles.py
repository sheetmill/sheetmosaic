"""Capture how Excel draws pivot table styles, from the screen and its display format (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.pivot_styles run
    uv run --group capture python -m capture.pivot_styles read      # the saved captures again
    uv run --group capture python -m capture.pivot_styles build PATH  # every window's workbook

Each window is a workbook of eight pivot tables of one source (sheet ``Data``: Region, City,
Product, Amount; two regions of two cities, two products), each with Region and City as row
fields, Product as its column field and the sum of Amount as its value, built by xlio's pivot
writer with its cells from xlrecalc's pivot computation, as Excel lays them out. Windows:

- ``presets_1`` and ``presets_2``: sixteen built-in styles across Light, Medium and Dark, in
  compact form with the options Excel sets on a new table (row and column headers, no stripes);
- ``forms``: compact, outline and tabular form in three styles;
- ``flags``: PivotStyleMedium9 and PivotStyleLight16 with each option alone, none, and both
  stripes.

Measured for every cell of a 12 by 6 box at each table's corner, as ``tables`` measures a
table's: Excel's display format (fill, font color, bold, italic, underline, strikethrough, font
name) and across every edge the device pixels from 3 screen points before it to 3 after, so
that each edge can be classified (none, gridline, thin, medium, thick, double; their colors).
``read`` writes ``tests/captures/pivot_styles.tsv.gz``.
"""

from __future__ import annotations

import gzip
import io
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from capture import cli
from capture.tables import EDGES, READS, _strip, runs

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "pivot_styles"
OUTPUT = ROOT / "tests" / "captures" / "pivot_styles.tsv.gz"
ZOOMS = (100,)
MARKERS = ("A1", "Z34")
BOX = (12, 6)
"""Rows and columns measured from each table's corner."""
PLACES = tuple((3 + 15 * (k // 4), 2 + 6 * (k % 4)) for k in range(8))
"""Each table's top-left cell (row, column), four across and two down."""
COLUMNS = ("window", "table", "cell", "row", "column", *READS, *(f"edge_{e}" for e in EDGES))
SOURCE = (
    ("Region", "City", "Product", "Amount"),
    *(
        (region, city, product, amount)
        for (region, city), base in zip(
            (("East", "Boston"), ("East", "Miami"), ("West", "Denver"), ("West", "Seattle")),
            (10, 20, 30, 40),
            strict=True,
        )
        for product, amount in (("A", base + 1), ("B", base + 2))
    ),
)


@dataclass(frozen=True)
class Table:
    """One pivot table: its style and options, and its form."""

    name: str
    style: str
    row_headers: bool = True
    column_headers: bool = True
    row_stripes: bool = False
    column_stripes: bool = False
    last_column: bool = True
    form: str = "compact"


def _styles(names: tuple[str, ...]) -> tuple[Table, ...]:
    return tuple(Table(n.replace("PivotStyle", ""), n) for n in names)


M9, L16 = "PivotStyleMedium9", "PivotStyleLight16"
WINDOWS: dict[str, tuple[Table, ...]] = {
    "presets_1": _styles(("PivotStyleLight1", "PivotStyleLight8", L16, "PivotStyleLight19",
                          "PivotStyleMedium2", M9, "PivotStyleMedium14", "PivotStyleMedium28")),
    "presets_2": _styles(("PivotStyleDark1", "PivotStyleDark4", "PivotStyleDark11",
                          "PivotStyleDark28", "PivotStyleLight24", "PivotStyleMedium21",
                          "PivotStyleLight12", "PivotStyleMedium25")),
    "forms": (
        Table("Medium9 compact", M9), Table("Medium9 outline", M9, form="outline"),
        Table("Medium9 tabular", M9, form="tabular"), Table("Light16 outline", L16, form="outline"),
        Table("Light16 tabular", L16, form="tabular"),
        Table("Dark4 tabular", "PivotStyleDark4", form="tabular"),
    ),
    "flags": (
        Table("Medium9 none", M9, False, False, last_column=False),
        Table("Medium9 row headers", M9, True, False, last_column=False),
        Table("Medium9 column headers", M9, False, True, last_column=False),
        Table("Medium9 row stripes", M9, False, False, True, last_column=False),
        Table("Medium9 column stripes", M9, False, False, False, True, last_column=False),
        Table("Medium9 both stripes", M9, True, True, True, True),
        Table("Light16 row stripes", L16, True, True, True),
        Table("Light16 column stripes", L16, True, True, False, True),
    ),
}  # fmt: skip


def cells(window: str) -> list[tuple[str, str, int, int]]:
    """Each measured cell: its table, address, and row and column in the table's box."""
    return [
        (table.name, f"{get_column_letter(column + dc)}{row + dr}", dr, dc)
        for table, (row, column) in zip(WINDOWS[window], PLACES, strict=False)
        for dr in range(BOX[0])
        for dc in range(BOX[1])
    ]


def measured(window: str) -> list[str]:
    return ["A1", *(c for _, c, _, _ in cells(window))]


def fill(window: str) -> Any:
    def write(ws: Any) -> list[str]:
        data = ws.parent.create_sheet("Data")
        for record in SOURCE:
            data.append(list(record))
        return measured(window)

    return write


def _refresh(form: str) -> Any:
    """A table's refresh: xlrecalc's computation of the source, as xlio's writer takes it; in
    tabular form the subtotals below their groups, as Excel lays them out there."""
    import xlio
    from xlio.edit import PivotRefresh
    from xlrecalc import pivot

    names = SOURCE[0]
    source = {n: [r[k] for r in SOURCE[1:]] for k, n in enumerate(names)}
    fields = {"Region": pivot.Field(subtotal_top=False)} if form == "tabular" else None
    result = pivot.compute(source, rows=["Region", "City"], columns=["Product"],
                           values=[("Amount", "sum")], order="build", fields=fields,
                           platform="windows")  # fmt: skip

    def lines(found: Any) -> list[Any]:
        out = []
        for line in found:
            kind = {"item": "data", "grand": "grand"}.get(line.kind) or (
                line.function or "default")  # fmt: skip
            members = tuple(xlio.ALL_ITEMS if m == pivot.ALL_ITEMS else m for m in line.members)
            out.append(xlio.PivotLine(kind, 0, members))
        return out

    return PivotRefresh(
        source=source,
        items={n: [xlio.PivotItem("data", i.shared, i.value, missing=i.missing) for i in items]
               for n, items in result.items.items()},
        shared_items=dict(result.shared_items),
        row_lines=lines(result.row_lines),
        column_lines=lines(result.column_lines),
        values=dict(result.values),
        refreshed_by=None,
    )  # fmt: skip


def postprocess(window: str) -> Any:
    def edit(path: Path) -> None:
        import xlio
        import xlio.edit

        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(path.read_bytes()), platform="windows") as package:
            sheet = package.sheet("Sheet")
            for k, (table, (row, column)) in enumerate(zip(WINDOWS[window], PLACES,
                                                           strict=False)):  # fmt: skip
                style = xlio.PivotStyleInfo(
                    table.style, table.row_headers, table.column_headers, table.row_stripes,
                    table.column_stripes, table.last_column,
                )  # fmt: skip
                sheet.add_pivot_table(
                    f"Data!A1:D{len(SOURCE)}", _refresh(table.form), row=row, column=column,
                    rows=["Region", "City"], columns=["Product"], values=[("Amount", "sum")],
                    form=table.form, style=style, name=f"P{k + 1}", autofit_columns=False,
                )  # fmt: skip
            package.save_to(out)
        path.write_bytes(out.getvalue())

    return edit


def build(folder: Path) -> list[Path]:
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"pivot_styles_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    records = []
    for table, cell, row, column in cells(window):
        edges = ["top", "left"]
        if row == BOX[0] - 1:
            edges.append("bottom")
        if column == BOX[1] - 1:
            edges.append("right")
        record = {"window": window, "table": table, "cell": cell, "row": str(row),
                  "column": str(column)}  # fmt: skip
        record |= {key: cap.value(cell, read) or "" for key, read in READS.items()}
        record |= {f"edge_{e}": runs(_strip(cap, cell, e)) for e in edges}
        records.append(record)
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=measured(window), out=BUILD_DIR / window, markers=MARKERS,
                zooms=ZOOMS, name=f"pivot_styles_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``pivot_styles.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / next(iter(WINDOWS)))
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: pivot_styles\n" + "\t".join(COLUMNS) + "\n")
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
