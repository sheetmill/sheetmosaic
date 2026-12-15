"""Capture how Excel layers a sheet's drawn objects, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run drawing_layers
    uv run --group capture python -m capture.screen read drawing_layers  # the saved captures again
    uv run --group capture python -m capture.drawing_layers build PATH   # the workbooks only

ARCHITECTURE.md §4.22. Shapes (rectangles of one solid fill and no outline), pictures of one color
and groups of both, written into the drawing after the save (``capture/drawing.py``), each object
in a color of its own. One sheet at zoom 100, default column widths and row heights but for the
hidden row 21 and the hidden column AJ. The same sheet is captured in three workbooks, one for
each ``showObjects`` (``all``, ``placeholders``, ``none``: the windows). Groups of cases:

- ``order``: two objects overlapping, the second in the file over the first: a shape under a
  picture, a picture under a shape, a shape under a shape, an absolute shape over a two-cell
  picture.
- ``anchors``: a shape under each anchor kind, with offsets, over the hidden row, wholly in it,
  and starting in the hidden column.
- ``hidden``: a hidden shape, a hidden group, a group with a hidden member.
- ``groups``: a group of a shape and a picture; with a member turned 30 degrees; flipped
  horizontally; turned 90 degrees; a group in a group; a group whose own offset and size are not
  its anchor's; a group whose child extent is twice its size.
- ``rotation``: a shape turned 30 and 90 degrees; shapes of unequal sides turned 90, 60 and 150.

Measured per object, in its case's scan region (``region``): the bounding box of the pixels within
40 of its color, in points from A1's top-left corner (``left``, ``top``, ``right``, ``bottom``),
and their area in square points (``area``), which tells what an object over it hides; empty
where nothing of its color is drawn. Per case, the bounding box of every pixel drawn that is
neither the paper, a gridline nor an object's color (``ink_*``): what a placeholder draws.
``read`` writes ``tests/captures/drawing_layers.tsv``. The Windows job group ``drawing_layers``
captures the same windows.
"""

from __future__ import annotations

import sys
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli, xmlform
from capture.drawing import EMU, Drawn, Group, Pic, Shape, add_pictures, png
from capture.picture_place import PALETTE, at

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "drawing_layers"
OUTPUT = ROOT / "tests" / "captures" / "drawing_layers.tsv"
ZOOMS = (100,)
HIDDEN_ROW = 21
HIDDEN_COLUMN = "AJ"
WINDOWS = ("all", "placeholders", "none")
"""The workbooks, by their ``showObjects``."""
COLUMNS = (
    "window", "group", "case", "object", "region", "color", "left", "top", "right", "bottom",
    "area", "ink_left", "ink_top", "ink_right", "ink_bottom",
)  # fmt: skip
MARKERS = ("B1", "AN49")
MORE = (
    (0, 200, 0), (200, 0, 0), (0, 0, 200), (255, 160, 120), (120, 200, 255), (160, 255, 120),
    (100, 40, 0), (0, 80, 100), (150, 150, 255), (255, 210, 90), (60, 60, 60), (0, 220, 180),
    (210, 120, 160), (90, 130, 30),
)  # fmt: skip
"""Colors past ``PALETTE``'s: saturated or dark, none near white, the gridline gray, magenta or
another's within 40."""
COLORS = (*PALETTE, *MORE)


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    region: tuple[str, str]
    """The scan region's top-left and bottom-right cells (none hidden)."""
    objects: tuple[Drawn, ...]
    """Top-level objects in z-order; every object (members too) is named, and drawn in its own
    color (``colors``)."""


def _two(
    start: str, end: str, dx0: float = 0, dy0: float = 0, dx1: float = 0, dy1: float = 0
) -> dict[str, Any]:
    return {"anchor": "twoCell", "start": at(start, dx0, dy0), "end": at(end, dx1, dy1)}


def _one(start: str, w: float, h: float, dx: float = 0, dy: float = 0) -> dict[str, Any]:
    return {
        "anchor": "oneCell",
        "start": at(start, dx, dy),
        "ext": (round(w * EMU), round(h * EMU)),
    }


def _abs(x: float, y: float, w: float, h: float) -> dict[str, Any]:
    size = (round(w * EMU), round(h * EMU))
    return {"anchor": "absolute", "pos": (round(x * EMU), round(y * EMU)), "ext": size}


def _s(name: str, **kwargs: Any) -> Shape:
    return Shape(name=name, **kwargs)


def _p(name: str, **kwargs: Any) -> Pic:
    return Pic(name=name, **{"anchor": "twoCell", **kwargs})


def _f(x: float, y: float, w: float, h: float) -> tuple[int, int, int, int]:
    """A member's frame in a group's child space of 1,000,000 by 1,000,000 EMU, from fractions."""
    return round(x * 1e6), round(y * 1e6), round(w * 1e6), round(h * 1e6)


def _g(name: str, anchor: dict[str, Any], members: tuple[Drawn, ...], **kwargs: Any) -> Group:
    """A group whose own offset and size and child space are all 1,000,000 EMU square, unless
    given otherwise."""
    space = (0, 0, 1_000_000, 1_000_000)
    return Group(name=name, members=members, **{"frame": space, "child": space, **anchor, **kwargs})


def _pair(
    group: str, name: str, column: str, lower: Callable[..., Drawn], upper: Callable[..., Drawn]
) -> Case:
    """Two objects overlapping in a region of 8 columns: the upper one covers the lower's right
    half over its whole height."""
    c = ord(column) - ord("A")
    letter = lambda k: chr(ord("A") + c + k)  # noqa: E731
    return Case(
        group,
        name,
        (f"{letter(0)}2", f"{letter(7)}8"),
        (
            lower(f"{name}: lower", **_two(f"{letter(1)}4", f"{letter(4)}7")),
            upper(f"{name}: upper", **_two(f"{letter(3)}3", f"{letter(6)}8")),
        ),
    )


CASES: tuple[Case, ...] = (
    _pair("order", "shape under picture", "B", _s, _p),
    _pair("order", "picture under shape", "J", _p, _s),
    _pair("order", "shape under shape", "R", _s, _s),
    Case(
        "order",
        "absolute over two-cell",
        ("B10", "I16"),
        (
            _p("absolute over two-cell: lower", **_two("C12", "H14")),
            _s("absolute over two-cell: upper", **_abs(180, 150, 40, 90)),
        ),
    ),
    Case(
        "anchors",
        "two-cell with offsets",
        ("J10", "P16"),
        (_s("two-cell with offsets", **_two("K11", "M14", 10, 4, 20, 6)),),
    ),
    Case("anchors", "one-cell", ("Q10", "W16"), (_s("one-cell", **_one("R11", 90, 40, 5, 3)),)),
    Case("anchors", "absolute", ("Z2", "AF9"), (_s("absolute", **_abs(1300, 60, 60, 30)),)),
    Case(
        "anchors",
        "two-cell over the hidden row",
        ("B18", "G24"),
        (_s("two-cell over the hidden row", **_two("C20", "E23")),),
    ),
    Case(
        "anchors",
        "two-cell wholly in the hidden row",
        ("H18", "M24"),
        (_s("two-cell wholly in the hidden row", **_two("I21", "K21", 0, 2, 0, 10)),),
    ),
    Case(
        "anchors",
        "one-cell in the hidden column",
        ("AH18", "AN24"),
        (_s("one-cell in the hidden column", **_one("AJ19", 60, 35, 5)),),
    ),
    Case(
        "hidden",
        "hidden shape",
        ("B26", "G32"),
        (_s("hidden shape", hidden=True, **_two("C27", "E30")),),
    ),
    Case(
        "hidden",
        "hidden group",
        ("H26", "M32"),
        (
            _g(
                "hidden group",
                _two("I27", "K30"),
                (_s("hidden group: member", frame=_f(0, 0, 1, 1)),),
                hidden=True,
            ),
        ),
    ),
    Case(
        "hidden",
        "group with a hidden member",
        ("N26", "S32"),
        (
            _g(
                "group with a hidden member",
                _two("O27", "Q30"),
                (
                    _s("group with a hidden member: shown", frame=_f(0, 0, 0.5, 1)),
                    _s("group with a hidden member: hidden", frame=_f(0.5, 0, 0.5, 1), hidden=True),
                ),
            ),
        ),
    ),
    Case(
        "groups",
        "shape and picture",
        ("B34", "H40"),
        (
            _g(
                "shape and picture",
                _two("C35", "F39"),
                (
                    _s("shape and picture: shape", frame=_f(0, 0, 0.5, 0.6)),
                    _p("shape and picture: picture", frame=_f(0.5, 0.4, 0.5, 0.6)),
                ),
            ),
        ),
    ),
    Case(
        "groups",
        "a member turned 30",
        ("I34", "O40"),
        (
            _g(
                "a member turned 30",
                _two("J35", "M39"),
                (_s("a member turned 30: member", frame=_f(0.25, 0.25, 0.5, 0.5), rotation=30),),
            ),
        ),
    ),
    Case(
        "groups",
        "flipped horizontally",
        ("P34", "V40"),
        (
            _g(
                "flipped horizontally",
                _two("Q35", "T39"),
                (
                    _s("flipped horizontally: left", frame=_f(0, 0, 0.25, 1)),
                    _s("flipped horizontally: top right", frame=_f(0.75, 0, 0.25, 0.5)),
                ),
                flip_h=True,
            ),
        ),
    ),
    Case(
        "groups",
        "turned 90",
        ("W34", "AE42"),
        (
            _g(
                "turned 90",
                _two("X36", "AB39"),
                (
                    _s("turned 90: left", frame=_f(0, 0, 0.5, 1)),
                    _p("turned 90: right", frame=_f(0.5, 0, 0.5, 1)),
                ),
                rotation=90,
            ),
        ),
    ),
    Case(
        "groups",
        "a group in a group",
        ("B42", "H48"),
        (
            _g(
                "a group in a group",
                _two("C43", "F47"),
                (
                    _s("a group in a group: outer member", frame=_f(0, 0, 0.5, 1)),
                    Group(
                        name="a group in a group: inner",
                        frame=_f(0.5, 0, 0.5, 1),
                        child=(0, 0, 1_000_000, 1_000_000),
                        members=(_s("a group in a group: inner member", frame=_f(0, 0.5, 1, 0.5)),),
                    ),
                ),
            ),
        ),
    ),
    Case(
        "groups",
        "own frame not its anchor's",
        ("I42", "O48"),
        (
            _g(
                "own frame not its anchor's",
                _two("J43", "M47"),
                (_s("own frame not its anchor's: member", frame=_f(0, 0, 1, 0.5)),),
                frame=(5_000_000, 3_000_000, 400_000, 900_000),
            ),
        ),
    ),
    Case(
        "groups",
        "child extent twice its size",
        ("P42", "V48"),
        (
            _g(
                "child extent twice its size",
                _two("Q43", "T47"),
                (_s("child extent twice its size: member", frame=_f(0, 0, 1, 1)),),
                child=(0, 0, 2_000_000, 2_000_000),
            ),
        ),
    ),
    Case(
        "rotation",
        "shape turned 30",
        ("W10", "AD16"),
        (_s("shape turned 30", rotation=30, **_two("Y11", "AA15")),),
    ),
    Case(
        "rotation",
        "shape turned 90",
        ("AH2", "AN16"),
        (_s("shape turned 90", rotation=90, **_two("AJ6", "AL9")),),
    ),
    # Asymmetric boxes, which tell whether a turned shape's frame is swapped as a picture's is:
    # the "shape turned 90" above is near square.
    Case(
        "rotation",
        "wide shape turned 90",
        ("T26", "Z32"),
        (_s("wide shape turned 90", rotation=90, **_two("U28", "X30")),),
    ),
    Case(
        "rotation",
        "narrow shape turned 60",
        ("AA26", "AG32"),
        (_s("narrow shape turned 60", rotation=60, **_two("AB29", "AD30")),),
    ),
    Case(
        "rotation",
        "narrow shape turned 150",
        ("AF34", "AN48"),
        (_s("narrow shape turned 150", rotation=150, **_two("AK40", "AM41")),),
    ),
)


def _named(objects: tuple[Drawn, ...]) -> list[Drawn]:
    found: list[Drawn] = []
    for obj in objects:
        found.append(obj)
        if isinstance(obj, Group):
            found += _named(obj.members)
    return found


def colors(cases: tuple[Case, ...] = CASES) -> dict[str, tuple[int, int, int]]:
    """Each object's color, by name (members too; groups get none)."""
    names = [o.name for case in cases for o in _named(case.objects) if not isinstance(o, Group)]
    if len(names) > len(COLORS) or len(set(names)) != len(names):
        raise ValueError("every object needs a color of its own and a name of its own")
    return dict(zip(names, COLORS, strict=False))


def _colored(obj: Drawn, shade: dict[str, tuple[int, int, int]]) -> Drawn:
    if isinstance(obj, Group):
        return replace(obj, members=tuple(_colored(m, shade) for m in obj.members))
    rgb = shade[obj.name]
    if isinstance(obj, Shape):
        return replace(obj, fill="".join(f"{c:02X}" for c in rgb))
    return replace(obj, image=png(4, 4, (rgb,)))


def objects(cases: tuple[Case, ...] = CASES) -> list[Drawn]:
    """Every case's objects, in z-order, in their colors."""
    shade = colors(cases)
    return [_colored(obj, shade) for case in cases for obj in case.objects]


def measured(cases: tuple[Case, ...] = CASES) -> list[str]:
    """Every cell whose geometry the measuring reads: A1 and each region's corners."""
    return ["A1", *dict.fromkeys(cell for case in cases for cell in case.region)]


def fill(ws: Any) -> list[str]:
    """Hide row 21 and column AJ; the regions' corners."""
    ws.row_dimensions[HIDDEN_ROW].hidden = True
    ws.column_dimensions[HIDDEN_COLUMN].hidden = True
    return measured()


def postprocess(window: str, cases: tuple[Case, ...] = CASES) -> Callable[[Path], None]:
    """The edit that adds the drawing and sets the workbook's ``showObjects``."""

    def edit(path: Path) -> None:
        add_pictures(path, objects(cases))
        if window == "all":
            return
        with zipfile.ZipFile(path) as archive:
            items = [(info, archive.read(info.filename)) for info in archive.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for info, data in items:
                if info.filename == "xl/workbook.xml":
                    data = _show(xmlform.standard_form(data.decode("utf-8")), window).encode()
                archive.writestr(info, data)

    return edit


def _show(text: str, window: str) -> str:
    if "<workbookPr" not in text:
        raise ValueError("the workbook has no workbookPr")
    return text.replace("<workbookPr", f'<workbookPr showObjects="{window}"', 1)


def build(folder: Path) -> list[Path]:
    """The three workbooks in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        wb.active.title = "Layers"
        fill(wb.active)
        path = folder / f"drawing_layers_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(
            fill,
            cells=measured(),
            out=BUILD_DIR / window,
            markers=MARKERS,
            zooms=ZOOMS,
            name=f"drawing_layers_{window}",
            postprocess=postprocess(window),
        )
    write()


def measure(cap: Any, window: str, cases: tuple[Case, ...] = CASES) -> list[dict[str, str]]:
    """A window's records: one an object, its case's ink on each."""
    from capture.picture_place import _gridline

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    shade = colors(cases)
    known = list(shade.values())
    records = []
    for case in cases:
        first, last = case.region
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]

        def points(px: int, edge: int, base: float) -> str:
            return f"{round(base + (px - edge) / scale, 3):g}"

        found: dict[tuple[int, int, int], list[tuple[int, int]]] = {}
        ink: list[tuple[int, int]] = []
        for y in range(top, bottom):
            for x in range(left, right):
                rgb = cap.image.pixel(x, y)
                near = next((c for c in known if _close(rgb, c, 40)), None)
                if near is not None:
                    found.setdefault(near, []).append((x, y))
                elif not _close(rgb, (255, 255, 255), 24) and not _close(rgb, cap.gridline, 24):
                    ink.append((x, y))
        extra = {}
        if ink:
            xs, ys = [p[0] for p in ink], [p[1] for p in ink]
            extra = {
                "ink_left": points(min(xs), left, x0), "ink_top": points(min(ys), top, y0),
                "ink_right": points(max(xs) + 1, left, x0),
                "ink_bottom": points(max(ys) + 1, top, y0),
            }  # fmt: skip
        for obj in _named(case.objects):
            if isinstance(obj, Group):
                continue
            want = shade[obj.name]
            record = {
                "window": window, "group": case.group, "case": case.name, "object": obj.name,
                "region": f"{first}:{last}", "color": "".join(f"{c:02X}" for c in want), **extra,
            }  # fmt: skip
            pixels = found.get(want, [])
            if pixels:
                xs, ys = [p[0] for p in pixels], [p[1] for p in pixels]
                record.update(
                    left=points(min(xs), left, x0),
                    top=points(min(ys), top, y0),
                    right=points(max(xs) + 1, left, x0),
                    bottom=points(max(ys) + 1, top, y0),
                    area=f"{round(len(pixels) / scale**2, 2):g}",
                )
            records.append(record)
    return records


def _close(a: tuple[int, ...], b: tuple[int, ...], limit: int) -> bool:
    return sum((p - q) ** 2 for p, q in zip(a, b, strict=False)) <= limit**2


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``drawing_layers.tsv``."""
    from capture.screen.run import header, load

    first: dict[str, str] = {}
    records: list[dict[str, str]] = []
    for window in WINDOWS:
        out = BUILD_DIR / window
        first = first or header(out)
        records += [record for cap in load(out) for record in measure(cap, window)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out_file:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out_file.write(f"# {key}: {value}\n")
        out_file.write("# suite: drawing_layers\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out_file.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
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
