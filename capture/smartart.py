"""Capture how Excel draws SmartArt diagrams, from the screen (route C).

    uv run --group capture python -m capture.smartart build PATH   # the workbook only
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.smartart run
    uv run --group capture python -m capture.smartart read         # the saved capture again

Only Excel for Windows inserts a diagram from a job (``add_smartart``), so the workbook is made in
two steps. The job opens the workbook ``build`` writes (the window's markers and nothing else),
inserts the six diagrams of ``CASES`` (``DIAGRAMS``: Basic Block List, Basic Process, Basic Cycle,
Organization Chart, Basic Venn and Alternating Picture Blocks, each at its cell at 240 by 150
points, with capital letters as its nodes' text), saves a copy, opens the copy in its place and
captures the window: what Excel draws from the diagrams as it saved them. The copy, without the
personal items Excel saves (``capture.excel_saved.scrub``), is ``MADE``, which ``run`` on the Mac
opens in place of the built workbook. The picture layout's placeholders stay empty.

Excel saves each diagram's data, layout, style and colors, and the diagram drawn
(``xl/diagrams/drawingN.xml``, ``dsp:drawing``). ``measure`` measures each shape of that saved
drawing (as xlio reads it, ``DiagramShape``) where the screen shows it: the box of its fill's
color, connected to a point of the shape no later shape covers, and the lines of its text's ink
within that box (text that differs from the fill by far), from the region's first cell's
gridlines as ``picture_place`` measures. A shape with no fill (a connector, a picture
placeholder's frame, an outline only) is recorded with its fill sampled and no box. ``read``
writes ``tests/captures/smartart.tsv``.
"""

from __future__ import annotations

import sys
from collections import deque
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "smartart"
OUTPUT = ROOT / "tests" / "captures" / "smartart.tsv"
MADE = ROOT / "tests" / "files" / "excel_smartart.xlsx"
"""The workbook with the six diagrams, as Excel for Windows saved it (the job's copy)."""
SAVED = "smartart_saved.xlsx"
"""The name the job saves Excel's copy under."""
ZOOMS = (100,)
MARKERS = ("A1", "T31")
CONTROL = "V1"
"""An unstyled cell above an unstyled one, whose bottom gridline gives the gray."""
LAYOUTS = "urn:microsoft.com/office/officeart/"
COLUMNS = ("case", "shape", "name", "fill", "left", "top", "right", "bottom", "lines")
EMU = 12_700


@dataclass(frozen=True)
class Case:
    name: str
    layout: str
    cell: str
    region: tuple[str, str]
    nodes: tuple[Any, ...]


CASES = (
    Case("block list", "2005/8/layout/default", "C3", ("B2", "G14"),
         ("ALPHA", "BRAVO", "CHARLIE", "DELTA", "ECHO")),
    Case("process", "2005/8/layout/process1", "I3", ("H2", "M14"), ("PLAN", "BUILD", "SHIP")),
    Case("cycle", "2005/8/layout/cycle2", "O3", ("N2", "S14"), ("NORTH", "EAST", "SOUTH", "WEST")),
    Case("org chart", "2005/8/layout/orgChart1", "C17", ("B16", "G28"),
         ({"text": "CHIEF", "nodes": ["LEFT", {"text": "RIGHT", "nodes": ["CLERK"]}]},)),
    Case("venn", "2005/8/layout/venn1", "I17", ("H16", "M28"), ("RED", "GREEN", "BLUE")),
    Case("picture blocks", "2008/layout/AlternatingPictureBlocks", "O17", ("N16", "S28"),
         ("FIRST", "SECOND", "THIRD")),
)  # fmt: skip
WIDTH, HEIGHT = 240, 150
"""Each diagram's size in points, as the job asks it."""


def steps() -> list[dict[str, Any]]:
    """The job's steps between ``open`` and the view: insert, save a copy, open the copy."""
    out: list[dict[str, Any]] = [
        {"op": "add_smartart", "id": f"smartart_{k}", "layout": LAYOUTS + case.layout,
         "range": f"Sheet!{case.cell}", "width": WIDTH, "height": HEIGHT,
         "nodes": list(case.nodes)}
        for k, case in enumerate(CASES)
    ]  # fmt: skip
    out.append({"op": "save_as", "name": SAVED, "format": "xlsx"})
    out.append({"op": "reopen", "name": SAVED})
    return out


def fill(ws: Any) -> list[str]:
    """The regions' corners and the control cell: the cells whose geometry is read."""
    return [CONTROL, *(cell for case in CASES for cell in case.region)]


def span() -> list[str]:
    """Every cell from A1 to the control cell's column and the last marker's row: the cells whose
    geometry the measure may need (each diagram's anchor), as the job reads its whole span."""
    last_column, _ = _split(CONTROL)
    _, last_row = _split(MARKERS[1])
    return [_name(c, r) for r in range(last_row + 1) for c in range(last_column + 1)]


def postprocess(path: Path) -> None:
    """On the Mac: the workbook Excel for Windows saved (``MADE``) in place of the built one."""
    path.write_bytes(MADE.read_bytes())


def build(folder: Path) -> list[Path]:
    """The workbook ``smartart.xlsx`` in ``folder``: the job's input, before any diagram."""
    from openpyxl.styles import PatternFill

    from capture.screen.window import MARKER

    wb = openpyxl.Workbook()
    fill(wb.active)
    for cell in MARKERS:
        wb.active[cell].fill = PatternFill("solid", fgColor="FF" + MARKER)
    path = folder / "smartart.xlsx"
    wb.save(path)
    return [path]


# Measuring -------------------------------------------------------------------------------------


def _column(letters: str) -> int:
    k = 0
    for ch in letters:
        k = k * 26 + ord(ch) - ord("A") + 1
    return k - 1


def _name(column: int, row: int) -> str:
    letters = ""
    column += 1
    while column:
        column, rest = divmod(column - 1, 26)
        letters = chr(ord("A") + rest) + letters
    return f"{letters}{row + 1}"


def _split(cell: str) -> tuple[int, int]:
    letters = "".join(ch for ch in cell if ch.isalpha())
    return _column(letters), int(cell[len(letters) :]) - 1


def diagrams(path: Path = MADE) -> list[tuple[Case, Any]]:
    """Each case and its diagram's frame (an xlio ``DrawingObject``), by its top-left cell."""
    import xlio

    book = xlio.open(path)
    try:
        drawing = book.sheets[0].drawing
        frames = [o for o in (drawing.objects if drawing else ()) if o.diagram is not None]
    finally:
        book.close()
    out = []
    for case in CASES:
        column, row = _split(case.cell)
        found = [f for f in frames if f.anchor.from_ is not None
                 and (f.anchor.from_.column, f.anchor.from_.row) == (column, row)]  # fmt: skip
        if len(found) != 1:
            raise ValueError(f"{case.name}: {len(found)} diagrams at {case.cell}")
        out.append((case, found[0]))
    return out


def _corner(cap: Any, marker: Any) -> tuple[float, float]:
    """A marker's place in sheet points from A1, by Excel's geometry of its cell."""
    cell = cap.geometry[_name(marker.column, marker.row)]
    origin = cap.geometry["A1"]
    return (cell["left"] - origin["left"] + marker.column_offset / EMU,
            cell["top"] - origin["top"] + marker.row_offset / EMU)  # fmt: skip


def _frame_box(cap: Any, frame: Any) -> tuple[float, float, float, float]:
    """The diagram frame's box in sheet points from A1: left, top, width, height."""
    anchor = frame.anchor
    left, top = _corner(cap, anchor.from_)
    if anchor.to is not None:
        right, bottom = _corner(cap, anchor.to)
        return left, top, right - left, bottom - top
    width, height = anchor.ext
    return left, top, width / EMU, height / EMU


def _boxes(cap: Any, frame: Any) -> list[tuple[Any, tuple[float, float, float, float] | None]]:
    """Each saved shape and its box in sheet points: the saved drawing at its size, centered in
    the frame (Excel for Windows draws it so; Excel for Mac lays it out again for its wider
    frame, centering most layouts at their size, which the seeds then still find)."""
    left, top, width, height = _frame_box(cap, frame)
    boxes = [s.box for s in frame.diagram.shapes if s.box is not None]
    if boxes:
        x0 = min(b[0] for b in boxes) / EMU
        x1 = max(b[0] + b[2] for b in boxes) / EMU
        y0 = min(b[1] for b in boxes) / EMU
        y1 = max(b[1] + b[3] for b in boxes) / EMU
        left += width / 2 - (x0 + x1) / 2
        top += height / 2 - (y0 + y1) / 2
    out = []
    for shape in frame.diagram.shapes:
        if shape.box is None:
            out.append((shape, None))
            continue
        x, y, w, h = (v / EMU for v in shape.box)
        out.append((shape, (left + x, top + y, w, h)))
    return out


def _far(a: tuple[int, int, int], b: tuple[int, int, int], limit: int) -> bool:
    return sum((p - q) ** 2 for p, q in zip(a, b, strict=True)) > limit**2


def measure(cap: Any) -> list[dict[str, str]]:
    """Every saved shape's record: its fill's box on screen and its text's lines of ink."""
    from capture.picture_place import _gridline

    paper = (255, 255, 255)
    scale = cap.grid.scale_x or cap.grid.scale
    origin = cap.geometry["A1"]
    records = []
    for case, frame in diagrams():
        first = case.region[0]
        gx, gy = _gridline(cap, first)
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]

        def px(x: float, y: float, gx: int = gx, gy: int = gy, x0: float = x0,
               y0: float = y0) -> tuple[int, int]:  # fmt: skip
            return round(gx + (x - x0) * scale), round(gy + (y - y0) * scale)

        def pt(p: int, edge: int, base: float) -> str:
            return f"{round(base + (p - edge) / scale, 3):g}"

        last = cap.geometry[case.region[1]]
        bound = px(last["left"] - origin["left"] + last["width"],
                   last["top"] - origin["top"] + last["height"])  # fmt: skip
        start = (gx + 2, gy + 2)
        shapes = _boxes(cap, frame)
        for k, (shape, box) in enumerate(shapes):
            record = {"case": case.name, "shape": str(k), "name": shape.name or ""}
            if box is None:
                records.append(record)
                continue
            later = [b for _, b in shapes[k + 1 :] if b is not None]
            if _bare(shape):
                record["fill"] = "none"  # nothing of its own to bound (a connector)
                records.append(record)
                continue
            seeds = _seeds(cap, box, later, px)
            if not seeds:
                record["fill"] = "covered"
                records.append(record)
                continue
            color = cap.image.pixel(*seeds[0])
            record["fill"] = "".join(f"{c:02X}" for c in color)
            if not _far(color, paper, 24):
                records.append(record)  # no fill: nothing to bound
                continue
            pixels: list[tuple[int, int]] = []
            for seed in seeds:  # a seed in a letter's counter adds no more than the counter
                if seed not in pixels:
                    pixels += _component(cap, seed, color, start, bound)
            xs = [p[0] for p in pixels]
            ys = [p[1] for p in pixels]
            left, top, right, bottom = min(xs), min(ys), max(xs) + 1, max(ys) + 1
            record.update(left=pt(left, gx, x0), top=pt(top, gy, y0),
                          right=pt(right, gx, x0), bottom=pt(bottom, gy, y0))  # fmt: skip
            inside = set(pixels)
            lines = []
            if not _has_text(shape):
                records.append(record)
                continue
            for band_top, band_bottom in _bands(cap, color, inside, (left, top, right, bottom)):
                found = [x for y in range(band_top, band_bottom) for x in range(left, right)
                         if (x, y) not in inside and _far(cap.image.pixel(x, y), color, 100)
                         and _enclosed(inside, x, y, left, right)]  # fmt: skip
                if found:
                    lines.append(",".join((pt(min(found), gx, x0), pt(band_top, gy, y0),
                                           pt(max(found) + 1, gx, x0),
                                           pt(band_bottom, gy, y0))))  # fmt: skip
            record["lines"] = ";".join(lines)
            records.append(record)
    return records


def _bare(shape: Any) -> bool:
    """A saved shape with no fill of its own (``noFill``): a connector, an outline."""
    fill = shape.shape.fill if shape.shape is not None else None
    return fill is not None and fill.kind == "noFill"


def _has_text(shape: Any) -> bool:
    body = shape.shape.text if shape.shape is not None else None
    return body is not None and any(run.text.strip() for p in body.paragraphs for run in p.runs)


def _seeds(cap: Any, box: tuple[float, float, float, float], later: list, px: Any) -> list:
    """Pixels well inside the shape that no later shape's box covers, of its fill's color."""
    left, top, width, height = box
    points = []
    for i in range(1, 10):
        for j in range(1, 10):
            x, y = left + width * i / 10, top + height * j / 10
            if any(b[0] <= x <= b[0] + b[2] and b[1] <= y <= b[1] + b[3] for b in later):
                continue
            points.append((abs(i - 5) + abs(j - 5), x, y))
    if not points:
        return []
    # the points whose neighbourhood is one color (not text's ink, not an edge) and neither the
    # paper nor a gridline (a turned arrow leaves much of its box bare); the shape's fill is the
    # color most of them show (an empty picture placeholder's icon shows white in the middle);
    # the seeds are the points of that color, the nearest the middle first
    bare = [(255, 255, 255), *([cap.gridline] if cap.gridline else [])]
    plain = []
    for _, x, y in sorted(points):
        cx, cy = px(x, y)
        around = {cap.image.pixel(cx + a, cy + b) for a in (-2, 0, 2) for b in (-2, 0, 2)}
        if len(around) == 1:
            color = around.pop()
            if all(_far(color, c, 24) for c in bare):
                plain.append(((cx, cy), color))
    if not plain:  # no fill shows: the middle's color is recorded, with no box
        _, x, y = min(points)
        return [px(x, y)]
    colors = [color for _, color in plain]
    common = max(set(colors), key=colors.count)
    return [at for at, color in plain if color == common]


def _component(cap: Any, seed: tuple[int, int], color: Any, start: Any, bound: Any) -> list:
    """The pixels near ``color`` connected to ``seed`` (4-connected), within the region: nearer
    the color than the gridline's gray (a light fill would follow the Mac's gridlines)."""
    gray = cap.gridline or (255, 255, 255)

    def near(rgb: tuple[int, int, int]) -> bool:
        own = sum((p - q) ** 2 for p, q in zip(rgb, color, strict=True))
        grid = sum((p - q) ** 2 for p, q in zip(rgb, gray, strict=True))
        return own <= 40**2 and own < grid

    seen = {seed}
    queue = deque([seed])
    out = []
    while queue:
        x, y = queue.popleft()
        out.append((x, y))
        for nx, ny in ((x + 1, y), (x - 1, y), (x, y + 1), (x, y - 1)):
            if (nx, ny) in seen or not (start[0] <= nx < bound[0] and start[1] <= ny < bound[1]):
                continue
            seen.add((nx, ny))
            if near(cap.image.pixel(nx, ny)):
                queue.append((nx, ny))
    return out


def _enclosed(inside: set, x: int, y: int, left: int, right: int) -> bool:
    """A pixel with the fill on both sides along its row: inside the shape, not past its edge."""
    return any((a, y) in inside for a in range(left, x)) and any(
        (a, y) in inside for a in range(x + 1, right)
    )


def _bands(cap: Any, color: Any, inside: set, box: tuple[int, int, int, int]) -> list:
    """Runs of rows inside the shape holding pixels far from the fill (its text's lines)."""
    left, top, right, bottom = box
    rows = [
        any((x, y) not in inside and _far(cap.image.pixel(x, y), color, 100)
            and _enclosed(inside, x, y, left, right) for x in range(left + 2, right - 2))
        for y in range(top + 2, bottom - 2)
    ]  # fmt: skip
    bands, at = [], None
    for k, inked in enumerate([*rows, False]):
        if inked and at is None:
            at = k
        elif not inked and at is not None:
            bands.append((top + 2 + at, top + 2 + k))
            at = None
    return bands


# Running ---------------------------------------------------------------------------------------


def run() -> None:
    """Capture the window of ``MADE`` (needs Excel and ``MADE``), then write the TSV."""
    from capture.screen.run import capture

    if not MADE.exists():
        raise SystemExit(f"{MADE} is missing: Excel for Windows makes it (capture job smartart)")
    capture(fill, cells=span(), out=BUILD_DIR, markers=MARKERS, zooms=ZOOMS,
            name="smartart", postprocess=postprocess)  # fmt: skip
    write()


def write() -> None:
    """Measure the saved capture again (no Excel) and write ``smartart.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [r for cap in load(BUILD_DIR) for r in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: smartart\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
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
