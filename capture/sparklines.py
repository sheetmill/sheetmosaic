"""Capture how Excel draws sparklines in their cells, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run sparklines
    uv run --group capture python -m capture.screen read sparklines  # the saved captures again
    uv run --group capture python -m capture.sparklines build PATH   # the workbook only

ARCHITECTURE.md §4.22. One sparkline group a case, its sparkline in one cell of the sheet
``Sparklines``, its data a row of the sheet ``Data`` (so no value is drawn beside it), written as
Excel 2010's extension after the save (``postprocess``). Each role a color of its own
(``ROLES``): the series, negative points, the axis, markers, and the high, low, first and last
points. Groups of cases:

- ``types``: line, column and win/loss over positive, mixed and blank-holding data.
- ``points``: markers, and each of high, low, first, last and negative points shown alone.
- ``axis``: the horizontal axis shown; a custom minimum and maximum; two sparklines sharing
  their group's scale; right to left; line weights.
- ``empty``: empty cells shown as gaps, zeros and spans.
- ``sizes``: a line and a column sparkline in cells of two widths and two heights.

A group sharing its scale has a second sparkline in the cell right of its case's, not measured.

Measured per case, inside its cell's gridlines (a role from two pixels up): for each role, the
bounding box of the pixels
that blend the paper with its color at least a third of the way (an anti-aliased line's edge
counts), in points from the cell's top-left corner, and their count in square
points (``<role>_box``, ``<role>_area``); and the series' extent in each column of device
pixels, top and bottom in points (``profile``: ``x:top-bottom`` runs), from which the plotted
points are read. ``read`` writes ``tests/captures/sparklines.tsv``. The Windows job group
``sparklines`` captures the same window.
"""

from __future__ import annotations

import sys
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli, xmlform

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "sparklines"
OUTPUT = ROOT / "tests" / "captures" / "sparklines.tsv"
ZOOMS = (100,)
MARKERS = ("A1", "K36")
ROLES = {
    "series": "1F77B4",
    "negative": "D62728",
    "axis": "BCBD22",
    "markers": "2CA02C",
    "first": "E377C2",
    "last": "17BECF",
    "high": "9467BD",
    "low": "8C564B",
}
"""Each role's color: saturated, none near another's, the paper, the gridline gray or magenta."""
DATA = {
    "positive": (3, 1, 4, 1, 5, 9),
    "mixed": (2, -1, 3, -2, 1, 0),
    "blanks": (1, None, 3, None, 5, 2),
    "small": (0.5, 0.25, 0.75, 0.5, 1, 0.25),
}
URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
STRAY = 2
"""The fewest pixels a role is counted from: a lone pixel is an anti-aliased edge of another
color (a pink marker's edge nearest purple), where no role Excel draws is that small."""
BLEND = 1 / 3
"""How far from the paper to a role's color a pixel counts for the role."""
COLUMNS = ("group", "case", "cell", "width", "height", *(
    f"{role}_{what}" for role in ROLES for what in ("box", "area")), "profile")  # fmt: skip


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    cell: str
    data: tuple[str, ...]
    """Each sparkline's data set (``DATA``): one, or more for a group sharing a scale."""
    attrs: dict[str, str] = field(default_factory=dict)
    """The ``x14:sparklineGroup``'s attributes besides its colors."""


def _cases() -> list[Case]:
    found: list[Case] = []

    def add(group: str, name: str, data: tuple[str, ...], **attrs: str) -> None:
        k = len(found)  # twelve cases a column, B, D and F, a spacer row between two
        found.append(Case(group, name, f"{'BDF'[k // 12]}{3 + 2 * (k % 12)}", data, attrs))

    for kind in ("line", "column", "stacked"):
        for data in ("positive", "mixed", "blanks"):
            add("types", f"{kind} {data}", (data,), type=kind)
    add("points", "line markers", ("mixed",), markers="1")
    for point in ("high", "low", "first", "last", "negative"):
        add("points", f"line {point}", ("mixed",), **{point: "1"})
        add("points", f"column {point}", ("mixed",), type="column", **{point: "1"})
    add("axis", "line axis", ("mixed",), displayXAxis="1")
    add("axis", "column axis", ("mixed",), type="column", displayXAxis="1")
    add("axis", "line custom scale", ("positive",), minAxisType="custom", maxAxisType="custom",
        manualMin="0", manualMax="10")  # fmt: skip
    add("axis", "column custom scale", ("positive",), type="column", minAxisType="custom",
        maxAxisType="custom", manualMin="-2", manualMax="10")  # fmt: skip
    add("axis", "line group scale", ("positive", "small"), minAxisType="group",
        maxAxisType="group")  # fmt: skip
    add("axis", "column group scale", ("positive", "small"), type="column", minAxisType="group",
        maxAxisType="group")  # fmt: skip
    add("axis", "line right to left", ("positive",), rightToLeft="1")
    add("axis", "column right to left", ("positive",), type="column", rightToLeft="1")
    add("axis", "line weight 0.25", ("positive",), lineWeight="0.25")
    add("axis", "line weight 2.25", ("positive",), lineWeight="2.25")
    for empty in ("gap", "zero", "span"):
        add("empty", f"line empty as {empty}", ("blanks",), displayEmptyCellsAs=empty)
    add("empty", "column empty as zero", ("blanks",), type="column", displayEmptyCellsAs="zero")
    for kind, rows in (("line", (28, 30)), ("column", (32, 34))):
        for size, column in (("narrow", "H"), ("wide", "J")):
            for height, r in zip(("short", "tall"), rows, strict=True):
                found.append(
                    Case("sizes", f"{kind} {size} {height}", f"{column}{r}", ("mixed",),
                         {"type": kind})
                )  # fmt: skip
    return found


CASES = tuple(_cases())
WIDTHS = {"B": 24, "D": 24, "F": 24, "H": 10, "J": 36}
"""Column widths in characters: B, D and F hold every case but the sizes, H and J the narrow
and the wide ones."""
HEIGHTS = {28: 15, 30: 45, 32: 15, 34: 45}
"""The sizes group's rows, short and tall, in points; every other case row is 30 pt."""


def fill(ws: Any) -> list[str]:
    """Size the case cells' columns and rows, and write the data sheet."""
    for letter, width in WIDTHS.items():
        ws.column_dimensions[letter].width = width
    for case in CASES:
        r = int(case.cell[1:])
        ws.row_dimensions[r].height = HEIGHTS.get(r, 30)
    data = ws.parent.create_sheet("Data")
    for k, values in enumerate(DATA.values(), 1):
        for j, value in enumerate(values, 1):
            if value is not None:
                data.cell(k, j, value)
    return [case.cell for case in CASES]


def sparkline_groups(cases: tuple[Case, ...]) -> str:
    """The sheet's extension holding ``cases``' sparkline groups."""
    return (
        f'<extLst><ext uri="{URI}" xmlns:x14="{X14}"><x14:sparklineGroups xmlns:xm="{XM}">'
        + "".join(_group(case) for case in cases)
        + "</x14:sparklineGroups></ext></extLst>"
    )


def _group(case: Case) -> str:
    rows = list(DATA)
    attrs = {"displayEmptyCellsAs": "gap", **case.attrs}
    text = "".join(f' {k}="{v}"' for k, v in attrs.items())
    colors = "".join(
        f'<x14:color{role.capitalize()} rgb="FF{rgb}"/>'
        for role, rgb in (
            ("series", ROLES["series"]), ("negative", ROLES["negative"]), ("axis", ROLES["axis"]),
            ("markers", ROLES["markers"]), ("first", ROLES["first"]), ("last", ROLES["last"]),
            ("high", ROLES["high"]), ("low", ROLES["low"]),
        )
    )  # fmt: skip
    column, row = case.cell[0], int(case.cell[1:])
    lines = "".join(
        f"<x14:sparkline><xm:f>Data!A{rows.index(d) + 1}:F{rows.index(d) + 1}</xm:f>"
        f"<xm:sqref>{chr(ord(column) + k)}{row}</xm:sqref></x14:sparkline>"
        for k, d in enumerate(case.data)
    )
    return (
        f"<x14:sparklineGroup{text}>{colors}<x14:sparklines>{lines}</x14:sparklines>"
        "</x14:sparklineGroup>"
    )


def postprocess(path: Path) -> None:
    """Add every case's sparkline group to the sheet ``Sparklines``."""
    ext = (
        f'<extLst><ext uri="{URI}" xmlns:x14="{X14}"><x14:sparklineGroups xmlns:xm="{XM}">'
        + "".join(_group(case) for case in CASES)
        + "</x14:sparklineGroups></ext></extLst>"
    )
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                if "<extLst>" in text:
                    raise ValueError("the sheet already holds an extLst")
                data = text.replace("</worksheet>", ext + "</worksheet>").encode("utf-8")
            archive.writestr(info, data)


def build(folder: Path) -> list[str]:
    """The workbook ``sparklines.xlsx`` in ``folder``; the case cells."""
    path = folder / "sparklines.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Sparklines"
    placed = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return placed


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=[case.cell for case in CASES],
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="sparklines",
        postprocess=postprocess,
    )
    write()


def _role(pixel: tuple[int, ...], colors: dict[str, tuple[int, ...]]) -> str | None:
    """The role whose color the pixel is a blend of with the paper, at least a third of the way
    (an anti-aliased line's edge is such a blend), within 16 of the blend; else ``None``.

    Of the roles it could blend, the nearest blend: an anti-aliased edge of one color can come
    within 16 of a lighter blend of another (a pink marker's edge of purple).
    """
    best, near = None, 16**2 + 1
    for role, color in colors.items():
        towards = [c - 255 for c in color]
        length = sum(v * v for v in towards)
        t = sum((p - 255) * v for p, v in zip(pixel, towards, strict=False)) / length
        miss = sum((p - (255 + t * v)) ** 2 for p, v in zip(pixel, towards, strict=False))
        if t >= BLEND and miss < near:
            best, near = role, miss
    return best


def roles(colors: dict[str, tuple[int, ...]]) -> Callable[[tuple[int, ...]], str | None]:
    """``_role`` for ``colors``, remembered for each pixel: a capture repeats most of its pixels
    (paper, gridlines, fills)."""
    known: dict[tuple[int, ...], str | None] = {}

    def role(pixel: tuple[int, ...]) -> str | None:
        if pixel not in known:
            known[pixel] = _role(pixel, colors)
        return known[pixel]

    return role


def measure(cap: Any, cases: tuple[Case, ...] = CASES) -> list[dict[str, str]]:
    """Every case's record: each role's box and area, and the series' profile, in its cell."""
    from capture.picture_place import _gridline

    scale = cap.grid.scale_x or cap.grid.scale
    rgb = {role: tuple(int(c[k : k + 2], 16) for k in (0, 2, 4)) for role, c in ROLES.items()}
    role_of = roles(rgb)

    def pt(value: float) -> str:
        return f"{round(value / scale, 3):g}"

    records = []
    for case in cases:
        left, top = _gridline(cap, case.cell)
        right, bottom = round(cap.edge(case.cell, "right")), round(cap.edge(case.cell, "bottom"))
        found: dict[str, list[tuple[int, int]]] = {role: [] for role in ROLES}
        for y in range(top + 1, bottom):
            for x in range(left + 1, right):
                pixel = cap.image.pixel(x, y)
                role = role_of(pixel)
                if role is not None:
                    found[role].append((x - left, y - top))
        record = {
            "group": case.group, "case": case.name, "cell": case.cell,
            "width": pt(right - left), "height": pt(bottom - top),
        }  # fmt: skip
        for role, pixels in found.items():
            if len(pixels) >= STRAY:
                xs, ys = [p[0] for p in pixels], [p[1] for p in pixels]
                record[f"{role}_box"] = (
                    f"{pt(min(xs))},{pt(min(ys))},{pt(max(xs) + 1)},{pt(max(ys) + 1)}"
                )
                record[f"{role}_area"] = f"{round(len(pixels) / scale**2, 2):g}"
        columns: dict[int, list[int]] = {}
        for x, y in found["series"]:
            columns.setdefault(x, []).append(y)
        record["profile"] = ";".join(
            f"{pt(x)}:{pt(min(ys))}-{pt(max(ys) + 1)}" for x, ys in sorted(columns.items())
        )
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``sparklines.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: sparklines\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        placed = build(args.folder)
        print(f"{len(placed)} cells in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
