"""Measure sheetmosaic's own HTML page of the ``fit_text`` sheet in WebKit (ARCHITECTURE.md §7.3).

    uv run --group capture python -m capture.fit_page run   # needs macOS and its Swift compiler
    uv run --group capture python -m capture.fit_page read  # the saved pictures again

``fit_text`` records where Excel draws the text of one window on each platform. This records where
the page draws it: the same sheet laid out for each platform, rendered with ``render(..., "html")``
as shipped, drawn by the WebKit macOS ships (``page_picture.swift``) and measured with the same
code, from the sheet's two marker cells: each one-line cell's ink box and baseline, each wrapped
cell's lines and their ink. It drives no Excel and uses no clipboard. Whatever fonts the machine
has are what the page can use: its bundled face comes with it, and Times New Roman is macOS's.

``run`` writes the pages and pictures to ``capture/build/fit_page/`` and then what ``read`` writes
from them: ``tests/captures/fit_page.tsv``, a row a cell and platform in ``fit_text``'s measured
columns. ``tests/test_fit_page.py`` compares the two.
"""

from __future__ import annotations

import datetime as dt
import platform as machine
import subprocess
import sys
from pathlib import Path
from typing import Any

from capture import cli, fit_text, text_style

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "fit_page"
OUTPUT = ROOT / "tests" / "captures" / "fit_page.tsv"
PICTURE = Path(__file__).with_name("page_picture.swift")
PLATFORMS = ("mac", "windows")
SIZE = (1000, 700)
"""The picture's size in CSS pixels: past the marker J20 on either platform."""
SCALE = 4.0
"""Image pixels a sheet point: a CSS pixel is 0.75 points and 3 image pixels."""
GRIDLINE = (212, 212, 212)
"""The gray the page draws gridlines in."""
MEASURED = (
    "lines", "line_tops", "ink_left", "ink_right", "ink_top", "ink_bottom", "baseline",
    "glyph_top", "line_inks",
)  # fmt: skip
COLUMNS = ("platform", "name", "cell", *MEASURED)


def _sheet(platform: str) -> Any:
    import sheetmosaic

    path = BUILD_DIR / "fit_text.xlsx"
    path.parent.mkdir(parents=True, exist_ok=True)
    fit_text.build(path)
    return sheetmosaic.read(path, platform=platform).layout("excel")


def run() -> None:
    """Render each platform's page, have WebKit draw it, then write the TSV."""
    import sheetmosaic

    tool = BUILD_DIR / "page_picture"
    webkit = ""
    for platform in PLATFORMS:
        page = BUILD_DIR / f"{platform}.html"
        html = sheetmosaic.render(_sheet(platform), "html", on_notice="ignore")
        page.write_text(html, encoding="utf-8")
        if not webkit:
            subprocess.run(["swiftc", "-O", str(PICTURE), "-o", str(tool)], check=True, timeout=300)
        command = [str(tool), str(page), str(page.with_suffix(".png")), *map(str, SIZE)]
        found = subprocess.run(command, capture_output=True, text=True, check=False, timeout=60)
        if found.returncode:
            sys.exit(f"WebKit drew no picture: {found.stdout.strip()} {found.stderr.strip()}")
        size, webkit = found.stdout.split()
        if size != f"{SIZE[0] * 3}x{SIZE[1] * 3}":
            sys.exit(f"the picture is {size}: the display's scale is not 2")
    (BUILD_DIR / "header.txt").write_text(
        f"# webkit: {webkit}, macOS {machine.mac_ver()[0]}\n"
        f"# date: {dt.date.today().isoformat()}; the page of the tree this file is committed in\n"
    )
    write()


def measure(platform: str) -> list[dict[str, str]]:
    """Every case of ``fit_text`` measured in the page's picture."""
    from capture.screen import png
    from capture.screen.run import Capture
    from capture.screen.window import locate

    laid = _sheet(platform)
    rows = {r.index: (r.y_pt, r.height_pt) for r in laid.rows}
    columns = {c.index: (c.x_pt, c.width_pt) for c in laid.columns}
    cases = text_style.cases(fit_text.GROUP)
    geometry = {}
    for cell in {"B2", "J20", *text_style._cells(cases)}:
        column, row = ord(cell[0]) - 64, int(cell[1:])
        (left, width), (top, height) = columns[column], rows[row]
        geometry[cell] = {"left": left, "top": top, "width": width, "height": height}
    image = png.read(BUILD_DIR / f"{platform}.png")
    grid, check = locate(image, geometry["B2"], geometry["J20"], SCALE)
    capture = Capture(100, image, grid, check, geometry, [], platform, measured_gridline=GRIDLINE)
    return text_style.group_records(capture, fit_text.GROUP)


def write(output: Path = OUTPUT) -> None:
    """Measure the saved pictures (no WebKit) and write ``output``."""
    records = [{"platform": p, **r} for p in PLATFORMS for r in measure(p)]
    with open(output, "w", encoding="utf-8", newline="\n") as out:
        out.write("# suite: fit_page (capture.fit_page)\n")
        out.write((BUILD_DIR / "header.txt").read_text())
        out.write(
            "# sheetmosaic's page of fit_text's sheet drawn by WebKit, measured as fit_text; "
            "platform: the Excel the sheet is laid out as\n"
        )
        out.write("\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {output}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"run": (), "read": ()})
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
