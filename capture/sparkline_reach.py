"""Capture whether Excel draws a sparkline past the sheet's values, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture \
        python -m capture.screen run sparkline_reach
    uv run --group capture python -m capture.screen read sparkline_reach  # the saved captures again
    uv run --group capture python -m capture.sparkline_reach build PATH   # the workbooks only

ARCHITECTURE.md §4.24. Two workbooks (the windows), each a sheet ``Sparklines`` and its data on
``Data``, written as ``capture/sparklines.py`` writes them: ``only``, a sheet holding no value
and one sparkline in D6; ``past``, values in A1:B3 and one sparkline in F12, past them. Measured
as the suite ``sparklines`` measures (its ``measure``): each role's box in the sparkline's cell,
empty where Excel draws nothing there. ``read`` writes ``tests/captures/sparkline_reach.tsv``.
"""

from __future__ import annotations

import sys
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli, sparklines, xmlform

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "sparkline_reach"
OUTPUT = ROOT / "tests" / "captures" / "sparkline_reach.tsv"
ZOOMS = (100,)
MARKERS = ("A1", "H14")
WINDOWS = {
    "only": sparklines.Case("reach", "a sheet of no value", "D6", ("mixed",), {"type": "column"}),
    "past": sparklines.Case("reach", "past the values", "F12", ("mixed",), {"type": "column"}),
}
COLUMNS = ("window", *sparklines.COLUMNS)


def fill(window: str) -> Callable[[Any], list[str]]:
    def write(ws: Any) -> list[str]:
        data = ws.parent.create_sheet("Data")
        for k, values in enumerate(sparklines.DATA.values(), 1):
            for j, value in enumerate(values, 1):
                if value is not None:
                    data.cell(k, j, value)
        if window == "past":
            for row in ws["A1:B3"]:
                for cell in row:
                    cell.value = cell.row * 10 + cell.column
        return [WINDOWS[window].cell]

    return write


def postprocess(window: str) -> Callable[[Path], None]:
    def edit(path: Path) -> None:
        ext = sparklines.sparkline_groups((WINDOWS[window],))
        with zipfile.ZipFile(path) as archive:
            items = [(info, archive.read(info.filename)) for info in archive.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for info, data in items:
                if info.filename == "xl/worksheets/sheet1.xml":
                    text = xmlform.standard_form(data.decode("utf-8"))
                    data = text.replace("</worksheet>", ext + "</worksheet>").encode("utf-8")
                archive.writestr(info, data)

    return edit


def build(folder: Path) -> list[Path]:
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        wb.active.title = "Sparklines"
        fill(window)(wb.active)
        path = folder / f"sparkline_reach_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    return [{"window": window, **r} for r in sparklines.measure(cap, (WINDOWS[window],))]


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=[WINDOWS[window].cell], out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"sparkline_reach_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``sparkline_reach.tsv``."""
    from capture.screen.run import header, load

    first: dict[str, str] = {}
    records: list[dict[str, str]] = []
    for window in WINDOWS:
        out = BUILD_DIR / window
        first = first or header(out)
        records += [r for cap in load(out) for r in measure(cap, window)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out_file:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out_file.write(f"# {key}: {value}\n")
        out_file.write("# suite: sparkline_reach\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out_file.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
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
