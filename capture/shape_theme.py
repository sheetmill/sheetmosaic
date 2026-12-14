"""Capture how Excel draws theme-styled shapes and scheme colors, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run shape_theme
    uv run --group capture python -m capture.screen read shape_theme  # the saved captures again
    uv run --group capture python -m capture.shape_theme build PATH   # the workbooks only

ARCHITECTURE.md §4.22. Three workbooks (the windows), the same cases under three themes: ``2007``
(the theme openpyxl writes, Office 2007's, whose fill styles are gradients and whose effect
styles are shadows), ``current`` (the current Office format scheme: flat fills, thin lines, one
shadow) and ``other`` (that scheme with other accent colors). One shape a case, written into
the drawing after the save (``capture/drawing.py``), in a scan region of 6 columns by 10 rows,
the shape 4 columns by 6 rows from the region's second column and row:

- Excel's default rectangle (``xdr:style``: line 2 in accent 1 shaded 15%, fill 1 in accent 1,
  effect 0, font minor in light 1), and its default line;
- each fill style (1 to 3, accent 2), line style (1 to 3, accent 3) and effect style (1 to 3,
  accent 4), and the background fill styles 1001 and 1002 (accent 5);
- solid fills of scheme colors with modifiers: ``lumMod``, ``lumMod`` with ``lumOff``,
  ``shade``, ``tint``, ``satMod``, and text 1 lightened.

Measured as the suite ``shape_effects`` measures: colors at 1 point steps along three lines
through each region (across its middle and a quarter of the way down the shape, and down its
middle). ``read`` writes ``tests/captures/shape_theme.tsv.gz``.
"""

from __future__ import annotations

import gzip
import re
import sys
import zipfile
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import Shape, add_pictures
from capture.picture_place import at
from capture.shape_text import _letter, region

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "shape_theme"
OUTPUT = ROOT / "tests" / "captures" / "shape_theme.tsv.gz"
ZOOMS = (100,)
MARKERS = ("A1", "AJ48")
COLUMNS = ("window", "case", "region", "profile", "start", "colors")
WINDOWS = ("2007", "current", "other")


@dataclass(frozen=True)
class Case:
    name: str
    paint: str
    style: str = ""
    geometry: str = "rect"


def _scheme(slot: str, *modifiers: tuple[str, int]) -> str:
    inner = "".join(f'<a:{name} val="{value}"/>' for name, value in modifiers)
    return (
        f'<a:schemeClr val="{slot}">{inner}</a:schemeClr>'
        if inner
        else f'<a:schemeClr val="{slot}"/>'
    )


def _style(line: tuple[int, str], fill: tuple[int, str], effect: tuple[int, str]) -> str:
    return (f'<xdr:style><a:lnRef idx="{line[0]}">{line[1]}</a:lnRef>'
            f'<a:fillRef idx="{fill[0]}">{fill[1]}</a:fillRef>'
            f'<a:effectRef idx="{effect[0]}">{effect[1]}</a:effectRef>'
            f'<a:fontRef idx="minor">{_scheme("lt1")}</a:fontRef></xdr:style>')  # fmt: skip


def _cases() -> list[Case]:
    a1 = _scheme("accent1")
    found = [
        Case("default", "", _style((2, _scheme("accent1", ("shade", 15000))), (1, a1), (0, a1))),
        Case("default line", "", _style((1, a1), (0, a1), (0, a1)), "straightConnector1"),
    ]
    found += [Case(f"fill {i}", "", _style((0, a1), (i, _scheme("accent2")), (0, a1)))
              for i in (2, 3)]  # fmt: skip
    found += [Case(f"line {i}", "", _style((i, _scheme("accent3")), (0, a1), (0, a1)))
              for i in (1, 2, 3)]  # fmt: skip
    found += [Case(f"effect {i}", "", _style((0, a1), (1, _scheme("accent4")), (i, a1)))
              for i in (1, 2, 3)]  # fmt: skip
    found += [Case(f"background {i}", "", _style((0, a1), (i, _scheme("accent5")), (0, a1)))
              for i in (1001, 1002)]  # fmt: skip
    solids = (
        ("lumMod 75", _scheme("accent1", ("lumMod", 75000))),
        ("lumMod 60 lumOff 40", _scheme("accent1", ("lumMod", 60000), ("lumOff", 40000))),
        ("shade 50", _scheme("accent2", ("shade", 50000))),
        ("tint 40", _scheme("accent2", ("tint", 40000))),
        ("satMod 200", _scheme("accent6", ("satMod", 200000))),
        ("tx1 lighter 50", _scheme("tx1", ("lumMod", 50000), ("lumOff", 50000))),
    )
    found += [Case(name, f"<a:solidFill>{color}</a:solidFill><a:ln><a:noFill/></a:ln>")
              for name, color in solids]  # fmt: skip
    return found


CASES = tuple(_cases())

_CURRENT_FORMATS = (
    '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:so'
    'lidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:'
    'lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><'
    'a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"'
    '/><a:tint val="73000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr">'
    '<a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:g'
    's></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:gradFill rotWithShape="1"><'
    'a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="10'
    '2000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phC'
    'lr"><a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/></a:schemeClr'
    '></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val'
    '="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" sca'
    'led="0"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng'
    '" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid'
    '"/><a:miter lim="800000"/></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:sol'
    'idFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="80'
    '0000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr'
    ' val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:l'
    "nStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle>"
    '<a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" d'
    'ist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha v'
    'al="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst><'
    'a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:sc'
    'hemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solid'
    'Fill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tin'
    't val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a'
    ':schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:sat'
    'Mod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/></a:schemeClr></a:gs><a:'
    'gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/><'
    '/a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:bgFillSt'
    "yleLst></a:fmtScheme>"
)
"""The current Office theme's format scheme, as Excel writes it."""

_OTHER_ACCENTS = ("E84C22", "FFBD47", "B64926", "FF8427", "CC9900", "B22600")


def _theme(window: str, text: str) -> str:
    if window == "2007":
        return text
    text = re.sub(r"<a:fmtScheme\b.*?</a:fmtScheme>", lambda _: _CURRENT_FORMATS, text, flags=re.S)
    if window == "other":
        for k, color in enumerate(_OTHER_ACCENTS, 1):
            text = re.sub(rf"(<a:accent{k}>\s*<a:srgbClr val=\")[0-9A-Fa-f]{{6}}",
                          lambda m, c=color: m.group(1) + c, text)  # fmt: skip
    return text


def shapes() -> list[Shape]:
    placed = []
    for k, case in enumerate(CASES):
        first, _ = region(k)
        column, row = first.rstrip("0123456789"), int(first.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
        start, end = at(f"{_letter(column, 1)}{row + 1}"), at(f"{_letter(column, 5)}{row + 7}")
        placed.append(Shape("twoCell", start, end, geometry=case.geometry, name=case.name,
                            paint=case.paint or " ", body=case.style or None))  # fmt: skip
    return placed


def measured() -> list[str]:
    return ["A1", *dict.fromkeys(c for k in range(len(CASES)) for c in region(k))]


def fill(window: str) -> Callable[[Any], list[str]]:
    def write(ws: Any) -> list[str]:
        return measured()

    return write


def postprocess(window: str) -> Callable[[Path], None]:
    def edit(path: Path) -> None:
        add_pictures(path, shapes())
        with zipfile.ZipFile(path) as archive:
            items = [(info, archive.read(info.filename)) for info in archive.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for info, data in items:
                if info.filename == "xl/theme/theme1.xml":
                    data = _theme(window, data.decode("utf-8")).encode("utf-8")
                archive.writestr(info, data)

    return edit


def build(folder: Path) -> list[Path]:
    """The workbooks ``shape_theme_<window>.xlsx`` in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"shape_theme_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Every case's three profiles: colors at 1 point steps from the region's gridlines."""
    from capture.picture_place import _gridline

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    records = []
    for k, case in enumerate(CASES):
        first, last = region(k)
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]
        width, height = (right - left) / scale, (bottom - top) / scale
        # The shape's rows, in points from the region's top: rows 2 to 7 of 10 at 15 pt; a
        # line a little off the rows' edges, so that no sample lies on a gridline.
        lines = {
            "h": ((0.0, 15.0 + 45.0 + 2.25), (1.0, 0.0), int(width)),
            "q": ((0.0, 15.0 + 22.5 + 2.25), (1.0, 0.0), int(width)),
            "v": ((width / 2 + 2.25, 0.0), (0.0, 1.0), int(height)),
        }
        for profile, ((sx, sy), (dx, dy), count) in lines.items():
            colors = []
            for n in range(count):
                px = left + int((sx + dx * (n + 0.5)) * scale)
                py = top + int((sy + dy * (n + 0.5)) * scale)
                colors.append("".join(f"{c:02X}" for c in cap.image.pixel(px, py)[:3]))
            records.append({
                "window": window, "case": case.name, "region": f"{first}:{last}",
                "profile": profile, "start": f"{round(x0 + sx, 3):g},{round(y0 + sy, 3):g}",
                "colors": ",".join(colors),
            })  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=measured(), out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"shape_theme_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``shape_theme.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: shape_theme\n" + "\t".join(COLUMNS) + "\n")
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
