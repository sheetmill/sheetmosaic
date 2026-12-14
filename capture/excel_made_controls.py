"""Have Excel itself add a list box and a drop-down, by script, and keep the workbook it saves.

    uv run --group capture python -m capture.excel_made_controls run

Writes items in D1:D5 with openpyxl, has Excel open the workbook, add a list box (its second
item selected) and a drop-down (its third) over them with the Standard Suite's ``make``
(``excel_made_controls.applescript``), and save a copy, which is kept as
``tests/files/excel_controls.xlsx`` without the personal items Excel saves
(``excel_saved.scrub``): a list box Excel made, for the suite ``controls`` to show.
"""

from __future__ import annotations

import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl

from capture import cli
from capture.excel_saved import CONTAINER_DIR, scrub

ROOT = Path(__file__).resolve().parents[1]
SOURCE = CONTAINER_DIR / "excel_controls_source.xlsx"
COPY = CONTAINER_DIR / "excel_controls.xlsx"
KEPT = ROOT / "tests" / "files" / "excel_controls.xlsx"
ITEMS = ("one", "two", "three", "four", "five")


def build() -> None:
    """The items in D1:D5."""
    wb = openpyxl.Workbook()
    for row, item in enumerate(ITEMS, 1):
        wb.active.cell(row, 4, item)
    CONTAINER_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(SOURCE)


def run() -> None:
    """Build, have Excel add the controls and save the copy, keep it for the suite."""
    build()
    if COPY.exists():
        COPY.unlink()
    script = Path(__file__).with_name("excel_made_controls.applescript")
    result = subprocess.run(
        ["osascript", str(script), str(SOURCE), str(COPY)],
        capture_output=True,
        text=True,
        check=False,
        timeout=120,
    )
    if result.returncode != 0:
        sys.exit(f"osascript failed: {result.stderr.strip()}")
    with zipfile.ZipFile(COPY) as archive:
        names = archive.namelist()
    print("\n".join(n for n in names if any(k in n for k in ("ctrl", "vml", "drawing"))))
    KEPT.parent.mkdir(parents=True, exist_ok=True)
    scrub(COPY, KEPT)
    print(f"kept {KEPT} ({KEPT.stat().st_size} bytes)")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": (), "run": ()})
    if args.action == "build":
        build()
    else:
        run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
