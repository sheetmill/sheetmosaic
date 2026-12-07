"""Capture the colors Excel's color scales give each cell, from its display format.

    uv run --group capture python -m capture.cf_scales build PATH  # the workbook only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.cf_scales run
    uv run --group capture python -m capture.cf_scales read  # the saved reads again

ARCHITECTURE.md §4.21. One workbook, one sheet, laid out as ``cf_rules``'s: each case
(:data:`CASES`) is one row, its values from column B on, an operand in column A where a case names
one, and one color scale over the case's range (``ranges``, else every value cell), or a scale and
a red-fill expression rule for the priority cases. Colors are chosen so that every channel moves
(red ``F8696B`` to green ``63BE7B``, with yellow ``FFEB84`` between, Excel's own presets), and
one scale steps a channel by sevenths, so that rounding shows. Groups:

- ``stops``: two-color and three-color scales from ``min`` to ``max`` over 0 to 10, with the
  midpoint at percentile 50 over skewed values, ``num`` stops inside the values (values beyond
  them), ``num`` stops in the wrong order, ``percent`` and ``percentile`` stops, negative and
  fractional values, a theme color.
- ``values``: text, logicals, blanks and errors among the numbers, all values equal (two and
  three colors), one number alone, two areas scaled together.
- ``formula``: a ``formula`` stop and a ``num`` stop whose value is a reference, to column A.
- ``priority``: a scale above and below a red-fill rule on the same cells.

Measured for every value cell: ``display format``'s fill and pattern and the text the cell shows.
``run`` saves the reads in ``capture/build/cf_scales/formats.tsv``; ``read`` writes
``tests/captures/cf_scales.tsv``, one row per value cell. No screenshot, no clipboard. The
Windows job (``capture.job`` group ``cf_scales``) reads the same with ``read_format display``.
"""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import ColorScale, FormatObject, Rule
from openpyxl.styles import Color, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_scales"
OUTPUT = ROOT / "tests" / "captures" / "cf_scales.tsv"
WORKBOOK = "cf_scales.xlsx"
SHEET = "scales"
FIRST, TOP = 2, 2
COLUMNS = ("group", "case", "cell", "value", "fill", "pattern", "text")
RED, YELLOW, GREEN = "FFF8696B", "FFFFEB84", "FF63BE7B"
NA = "=NA()"
ZERO_TEN = tuple(range(11))
SKEWED = (1, 2, 3, 4, 10, 100)


@dataclass(frozen=True)
class Case:
    """One row: a color scale of ``stops`` (cfvo type, value or ``None``) and ``colors``."""

    group: str
    name: str
    values: tuple[Any, ...]
    stops: tuple[tuple[str, str | None], ...]
    colors: tuple[Any, ...] = (RED, GREEN)
    ranges: str | None = None
    operand: Any = None
    fill_rule: str | None = None
    """``above`` or ``below``: a red-fill rule (formula ``TRUE``) above or below the scale."""


MIN_MAX = (("min", None), ("max", None))
THREE = (("min", None), ("percentile", "50"), ("max", None))

CASES: tuple[Case, ...] = (
    Case("stops", "min to max", ZERO_TEN, MIN_MAX),
    Case("stops", "min to max, three colors", ZERO_TEN, THREE, (RED, YELLOW, GREEN)),
    Case("stops", "three colors over skewed values", SKEWED, THREE, (RED, YELLOW, GREEN)),
    Case("stops", "num 2 to 8", ZERO_TEN, (("num", "2"), ("num", "8"))),
    Case("stops", "num 8 to 2", ZERO_TEN, (("num", "8"), ("num", "2"))),
    Case("stops", "percent 20 to 80", ZERO_TEN, (("percent", "20"), ("percent", "80"))),
    Case("stops", "percentile 10 to 90", SKEWED, (("percentile", "10"), ("percentile", "90"))),
    Case("stops", "negative and fractions", (-3, -1.5, -0.25, 0, 0.5, 2.75), MIN_MAX),
    Case("stops", "sevenths, red to blue", tuple(range(8)), MIN_MAX, ("FFFF0000", "FF0000FF")),
    Case("stops", "theme colors 5 to 6", ZERO_TEN, MIN_MAX, (Color(theme=5), Color(theme=6))),
    Case("values", "text, logicals, blanks, errors", (0, "x", 5, True, None, NA, 10, "7"), MIN_MAX),
    Case("values", "all equal", (5, 5, 5, 5), MIN_MAX),
    Case("values", "all equal, three colors", (5, 5, 5, 5), THREE, (RED, YELLOW, GREEN)),
    Case("values", "one number", ("a", 4, None), MIN_MAX),
    Case(
        "values",
        "two areas together",
        (0, 1, 2, 9, 9, 8, 10),
        MIN_MAX,
        ranges="B{r}:D{r} F{r}:H{r}",
    ),
    Case(
        "formula", "formula stop $A$r", ZERO_TEN, (("formula", "$A${r}"), ("max", None)), operand=6
    ),
    Case("formula", "num stop $A$r", ZERO_TEN, (("num", "$A${r}"), ("max", None)), operand=6),
    Case("priority", "scale above a fill rule", ZERO_TEN, MIN_MAX, fill_rule="below"),
    Case("priority", "scale below a fill rule", ZERO_TEN, MIN_MAX, fill_rule="above"),
)


def row_of(case: Case) -> int:
    return TOP + CASES.index(case)


def cells_of(case: Case) -> list[str]:
    row = row_of(case)
    return [f"{get_column_letter(FIRST + k)}{row}" for k in range(len(case.values))]


def all_cells() -> list[str]:
    return [cell for case in CASES for cell in cells_of(case)]


def _ranges(case: Case) -> str:
    row = row_of(case)
    if case.ranges is not None:
        return case.ranges.format(r=row)
    return f"{get_column_letter(FIRST)}{row}:{get_column_letter(FIRST + len(case.values) - 1)}{row}"


def _color(color: Any) -> Color:
    return color if isinstance(color, Color) else Color(rgb=color)


def _scale(case: Case) -> Rule:
    stops = [
        FormatObject(type=kind, val=value.format(r=row_of(case)) if value else None)
        for kind, value in case.stops
    ]
    scale = ColorScale(cfvo=stops, color=[_color(c) for c in case.colors])
    return Rule(type="colorScale", colorScale=scale)


def fill(ws: Any) -> None:
    """Write every case into ``ws``."""
    ws.title = SHEET
    red = DifferentialStyle(fill=PatternFill(bgColor="FFFF0000"))
    for case in CASES:
        row = row_of(case)
        if case.operand is not None:
            ws.cell(row, 1, case.operand)
        for k, value in enumerate(case.values):
            if value is not None:
                ws.cell(row, FIRST + k, value)
        fill_rule = Rule(type="expression", dxf=red, formula=["TRUE"])
        if case.fill_rule == "above":
            ws.conditional_formatting.add(_ranges(case), fill_rule)
        ws.conditional_formatting.add(_ranges(case), _scale(case))
        if case.fill_rule == "below":
            ws.conditional_formatting.add(_ranges(case), fill_rule)


def build(path: Path) -> Path:
    wb = openpyxl.Workbook()
    fill(wb.active)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def box() -> str:
    """The range around every value cell."""
    last_row = TOP + len(CASES) - 1
    last_col = FIRST + max(len(c.values) for c in CASES) - 1
    return f"{get_column_letter(FIRST)}{TOP}:{get_column_letter(last_col)}{last_row}"


def run() -> None:
    """Open the workbook alone and read every value cell's display format (needs Excel)."""
    from capture.screen.run import write_tsv
    from capture.screen.session import CONTAINER, ExcelSession, environment

    edition = os.environ.get("EXCEL_EDITION")
    if not edition:
        raise SystemExit("state the Excel edition (Excel > About Excel) in EXCEL_EDITION")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    (CONTAINER / "sheetmosaic-capture").mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "sheetmosaic-capture" / f"cf_scales_{os.getpid()}.xlsx"
    found = environment(edition)
    session = ExcelSession(path, evidence=BUILD_DIR / "excel_timeouts")
    try:
        build(path)
        with session:
            rows = session.read_cells(all_cells())
    finally:
        path.unlink(missing_ok=True)
    found["suite"] = "cf_scales"
    found["workbooks_open_after"] = session.open_after or "unknown"
    write_tsv(BUILD_DIR / "formats.tsv", found, rows)
    write()


def records(found: dict[tuple[str, str], str]) -> list[dict[str, str]]:
    """One record per value cell, in case order."""
    from capture.cf_rules import _value_text

    out = []
    for case in CASES:
        for cell, value in zip(cells_of(case), case.values, strict=True):
            shown = found.get((cell, "display.fill"))
            if shown is None:
                raise ValueError(f"no display fill read for {cell} ({case.name})")
            out.append(
                {
                    "group": case.group,
                    "case": case.name,
                    "cell": cell,
                    "value": _value_text(value),
                    "fill": shown,
                    "pattern": found.get((cell, "display.pattern"), ""),
                    "text": found.get((cell, "geometry.text"), ""),
                }
            )
    return out


def write(formats: Path | None = None, output: Path = OUTPUT) -> None:
    """Write ``cf_scales.tsv`` from a run's ``formats.tsv`` (no Excel)."""
    from capture.cf_rules import reads

    formats = formats or BUILD_DIR / "formats.tsv"
    if not formats.exists():
        sys.exit(f"not captured yet: no {formats}")
    head, found = reads(formats)
    lines = ["# platform: mac"] + [
        f"# {key}: {head[key]}"
        for key in ("excel", "build", "edition", "channel", "macos", "date")
        if key in head
    ]
    lines.append("# method: display format and string value (AppleScript)")
    write_records(output, lines, records(found))


def write_records(output: Path, head: list[str], found: list[dict[str, str]]) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n")
        out.write(
            "# group, case: the case (CASES in capture/cf_scales.py); cell: a value cell; value: "
            "what it holds; fill: the display format's (r,g,b); pattern: its pattern; text: the "
            "text the cell shows\n"
        )
        out.write("# suite: cf_scales\n" + "\t".join(COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record[c] for c in COLUMNS) + "\n")
    print(f"{len(found)} cells written to {output}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        print(f"{len(all_cells())} cells in {build(args.folder)}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
