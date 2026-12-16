"""Capture whether Excel shows a pivot table's own formats or its cells' styles on opening.

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.pivot_formats run
    uv run --group capture python -m capture.pivot_formats read      # the saved capture again
    uv run --group capture python -m capture.pivot_formats build PATH  # the workbook only

One pivot table, as ``pivot_styles`` builds its tables (compact form, PivotStyleLight16, whose
value cells take no fill), with one format of its own (``<formats>``: a red fill over its values,
``VALUES``) that its cells' styles do not carry, and its cache not refreshed on opening (no
``refreshOnLoad``). The cells' own styles disagree with the format both ways: ``OWN_NONE``, a value
cell the format covers, keeps its own style without a fill; ``OWN_GREEN``, another, has a green
fill of its own; ``LABEL_GREEN``, a row label the format does not cover, has a green fill of its
own. The other value cells keep their own styles, without a fill.

Measured for every cell of the table's box, as ``pivot_styles`` measures it (Excel's display
format and the edges), and the color on screen at the cell's middle, three device pixels below
its top gridline (``screen``), above any text. ``read`` writes
``tests/captures/pivot_formats.tsv.gz``.
"""

from __future__ import annotations

import gzip
import io
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from capture import cli, pivot_styles
from capture.tables import EDGES, READS, _strip, runs

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "pivot_formats"
OUTPUT = ROOT / "tests" / "captures" / "pivot_formats.tsv.gz"
ZOOMS = (100,)
MARKERS = ("A1", "K20")
CORNER = (3, 2)
"""The table's top-left cell (row, column): B3."""
BOX = (10, 5)
"""Rows and columns measured from the table's corner: the table (B3:E11) and a row and a column
past it."""
STYLE = "PivotStyleLight16"
RED = "FF0000"
GREEN = "00B050"
VALUES = '<pivotArea outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"/>'
"""The format's area: every value cell of the table (Excel's area when its values are selected)."""
OWN_NONE = "C6"
OWN_GREEN = "D6"
LABEL_GREEN = "B6"
COLUMNS = ("cell", "row", "column", *READS, "screen", *(f"edge_{e}" for e in EDGES))
WINDOW = "formats"


def cells() -> list[tuple[str, int, int]]:
    """Each measured cell: its address, and its row and column in the table's box."""
    row, column = CORNER
    return [
        (f"{get_column_letter(column + dc)}{row + dr}", dr, dc)
        for dr in range(BOX[0])
        for dc in range(BOX[1])
    ]


def measured() -> list[str]:
    return ["A1", *(c for c, _, _ in cells())]


def fill(ws: Any) -> list[str]:
    data = ws.parent.create_sheet("Data")
    for record in pivot_styles.SOURCE:
        data.append(list(record))
    return measured()


def postprocess(path: Path) -> None:
    """Add the table, then its format, the cells' own styles and the format's differential."""
    import xlio
    import xlio.edit

    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(path.read_bytes()), platform="windows") as package:
        sheet = package.sheet("Sheet")
        style = xlio.PivotStyleInfo(STYLE, True, True, False, False, True)
        sheet.add_pivot_table(
            f"Data!A1:D{len(pivot_styles.SOURCE)}", pivot_styles._refresh("compact"),
            row=CORNER[0], column=CORNER[1], rows=["Region", "City"], columns=["Product"],
            values=[("Amount", "sum")], form="compact", style=style, name="P1",
            autofit_columns=False,
        )  # fmt: skip
        package.save_to(out)
    path.write_bytes(out.getvalue())
    _edit(path)


def _edit(path: Path) -> None:
    import zipfile

    with zipfile.ZipFile(path) as source:
        parts = {info: source.read(info.filename) for info in source.infolist()}
    by_name = {info.filename: info for info in parts}
    styles = parts[by_name["xl/styles.xml"]].decode()
    sheet = parts[by_name["xl/worksheets/sheet1.xml"]].decode()
    table = parts[by_name["xl/pivotTables/pivotTable1.xml"]].decode()

    # a green fill, and a green copy of each cell style the green cells have
    fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', styles, re.S)
    assert fills is not None
    green = int(fills.group(1))
    solid = (
        f'<fill><patternFill patternType="solid"><fgColor rgb="FF{GREEN}"/></patternFill></fill>'
    )
    styles = styles.replace(
        fills.group(0), f'<fills count="{green + 1}">{fills.group(2)}{solid}</fills>'
    )
    xfs = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles, re.S)
    assert xfs is not None
    records = re.findall(r"<xf [^>]*?(?:/>|>.*?</xf>)", xfs.group(2), re.S)
    added = []
    for cell in (OWN_GREEN, LABEL_GREEN):
        own = re.search(rf'<c r="{cell}"(?: s="(\d+)")?', sheet)
        assert own is not None, cell
        base = records[int(own.group(1) or 0)]
        copy = re.sub(r'fillId="\d+"', f'fillId="{green}" applyFill="1"', base, count=1)
        index = len(records) + len(added)
        added.append(copy)
        sheet = re.sub(rf'<c r="{cell}"(?: s="\d+")?', f'<c r="{cell}" s="{index}"', sheet, count=1)
    styles = styles.replace(
        xfs.group(0),
        f'<cellXfs count="{len(records) + len(added)}">{xfs.group(2)}{"".join(added)}</cellXfs>',
    )
    # the red differential format, the only one
    assert "<dxfs" not in styles
    red = f'<dxfs count="1"><dxf><fill><patternFill patternType="solid"><bgColor rgb="FF{RED}"/></patternFill></fill></dxf></dxfs>'  # noqa: E501
    styles = styles.replace("<tableStyles", red + "<tableStyles", 1)
    # the table's own format over its values
    record = f'<formats count="1"><format dxfId="0">{VALUES}</format></formats>'
    table = table.replace("</dataFields>", "</dataFields>" + record, 1)
    assert record in table
    caches = [i for i in parts if i.filename.startswith("xl/pivotCache/pivotCacheDefinition")]
    assert not any(b"refreshOnLoad" in parts[i] for i in caches)

    edited = {"xl/styles.xml": styles, "xl/worksheets/sheet1.xml": sheet,
              "xl/pivotTables/pivotTable1.xml": table}  # fmt: skip
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for info, data in parts.items():
            text = edited.get(info.filename)
            target.writestr(info, text.encode() if text is not None else data)


def build(folder: Path) -> list[Path]:
    wb = openpyxl.Workbook()
    fill(wb.active)
    path = folder / "pivot_formats.xlsx"
    wb.save(path)
    postprocess(path)
    return [path]


def _screen(cap: Any, cell: str) -> str:
    """The color at the cell's middle, three device pixels below its top gridline."""
    x, y = round(cap.edge(cell, "cx")), round(cap.edge(cell, "top")) + 3
    return "".join(f"{c:02X}" for c in cap.image.pixel(x, y)[:3])


def measure(cap: Any) -> list[dict[str, str]]:
    records = []
    for cell, row, column in cells():
        edges = ["top", "left"]
        if row == BOX[0] - 1:
            edges.append("bottom")
        if column == BOX[1] - 1:
            edges.append("right")
        record = {"cell": cell, "row": str(row), "column": str(column)}
        record |= {key: cap.value(cell, read) or "" for key, read in READS.items()}
        record["screen"] = _screen(cap, cell)
        record |= {f"edge_{e}": runs(_strip(cap, cell, e)) for e in edges}
        records.append(record)
    return records


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(fill, cells=measured(), out=BUILD_DIR / WINDOW, markers=MARKERS, zooms=ZOOMS,
            name="pivot_formats", postprocess=postprocess)  # fmt: skip
    write()


def write() -> None:
    """Measure the saved capture again (no Excel) and write ``pivot_formats.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOW)
    records = [r for cap in load(BUILD_DIR / WINDOW) for r in measure(cap)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: pivot_formats\n" + "\t".join(COLUMNS) + "\n")
    lines += ["\t".join(r.get(c, "") for c in COLUMNS) + "\n" for r in records]
    with open(OUTPUT, "wb") as raw, gzip.GzipFile(fileobj=raw, mode="wb", mtime=0) as out:
        out.write("".join(lines).encode("utf-8"))
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        paths = build(args.folder)
        print(f"{len(paths)} workbook in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
