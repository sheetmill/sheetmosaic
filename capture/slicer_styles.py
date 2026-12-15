"""Capture how Excel draws slicers and timelines in custom styles, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.slicer_styles run
    uv run --group capture python -m capture.slicer_styles read      # the saved captures again
    uv run --group capture python -m capture.slicer_styles build PATH  # the workbooks only

Windows built as ``slicers`` and ``timelines`` build theirs, each slicer or timeline in a
custom style of the workbook's own, written as Excel saves one (``style_xml``): the whole and
the header as a table style of neither tables nor pivot tables (``tableStyles``, its formats in
``dxfs``), the rest as the extension's slicer or timeline style of the same name (its formats in
the extension's ``x14:dxfs``). Windows:

- ``slicers``: ``SLICER_STYLES``, a style setting every element Excel offers but the hovered
  ones, one setting a single element, one setting none, one only its header, one only its whole,
  one its buttons' borders alone;
- ``timelines``: ``TIMELINE_STYLES`` that set only the whole, only the header, or nothing;
- ``timelines_items``: those that set the timeline's own elements (its labels and blocks), all
  or one. Written as [MS-XLSX] describes them, Excel refuses the workbook on both platforms;
- ``timelines_saved``: the same styles written as Excel saves them (``saved``): the timeline
  style's formats in an extension of their own (``x15:dxfs``), numbered in the reverse of the
  order of its elements;
- ``slicers_missing``, ``timelines_missing``: one slicer or timeline naming a style the workbook
  does not hold, in a workbook of no custom styles;
- ``slicers_headless``: slicers in built-in styles, in one and two columns, their headers hidden
  (``showCaption="0"``): where the buttons go without one.

A style setting no item element is written without its list of elements: Excel refuses a
workbook where that list is present and empty, on both platforms. A window Excel refuses is
recorded as one row, ``refused:`` and Excel's message.

Each region is kept whole as ``slicers`` keeps one. ``read`` writes
``tests/captures/slicer_styles.tsv.gz`` and ``tests/captures/timeline_styles.tsv.gz``.
"""

from __future__ import annotations

import gzip
import io
import sys
import zipfile
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli, preset_shapes, slicers, timelines

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "slicer_styles"
OUTPUTS = {
    "slicers": ROOT / "tests" / "captures" / "slicer_styles.tsv.gz",
    "timelines": ROOT / "tests" / "captures" / "timeline_styles.tsv.gz",
}
SUITES = {"slicers": "slicer_styles", "timelines": "timeline_styles"}
"""Each kind's suite: the file its windows' records go to."""
ZOOMS = (100,)
MARKERS = preset_shapes.MARKERS
WINDOWS = ("slicers", "timelines", "timelines_items", "slicers_missing", "timelines_missing",
           "slicers_headless", "timelines_saved")  # fmt: skip


def _dxf(fill: str = "", font: str = "", bold: bool = False, italic: bool = False,
         border: str = "", style: str = "thin") -> str:  # fmt: skip
    """A differential format: a solid fill, a font's color and styles, a border on every side."""
    out = []
    if font or bold or italic:
        color = f'<color rgb="FF{font}"/>' if font else ""
        out.append(f"<font>{'<b/>' if bold else ''}{'<i/>' if italic else ''}{color}</font>")
    if fill:
        out.append(f'<fill><patternFill><bgColor rgb="FF{fill}"/></patternFill></fill>')
    if border:
        sides = "".join(f'<{s} style="{style}"><color rgb="FF{border}"/></{s}>'
                        for s in ("left", "right", "top", "bottom"))  # fmt: skip
        out.append(f"<border>{sides}</border>")
    return f"<dxf>{''.join(out)}</dxf>"


TABLE_ELEMENTS = ("wholeTable", "headerRow")
"""The elements Excel saves in a custom slicer or timeline style's table style."""
SLICER_STYLES: dict[str, dict[str, str]] = {
    "Every": {
        "wholeTable": _dxf(fill="F2F2F2", border="7030A0"),
        "headerRow": _dxf(fill="7030A0", font="FFFFFF", bold=True),
        "selectedItemWithData": _dxf(fill="FFC000", font="000000"),
        "selectedItemWithNoData": _dxf(fill="FFE699", font="808080"),
        "unselectedItemWithData": _dxf(fill="DDEBF7", font="1F4E79"),
        "unselectedItemWithNoData": _dxf(fill="EDEDED", font="A6A6A6"),
    },
    "Chosen": {"selectedItemWithData": _dxf(fill="FF0000")},
    "Nothing": {},
    "Header": {"headerRow": _dxf(fill="00B050", font="FFFFFF", italic=True)},
    "Whole": {"wholeTable": _dxf(fill="FCE4D6", border="C65911")},
    "Borders": {
        "selectedItemWithData": _dxf(border="C00000", style="medium"),
        "unselectedItemWithData": _dxf(border="00B0F0"),
    },
}
"""Each custom slicer style by name: its elements' formats."""
TIMELINE_STYLES: dict[str, dict[str, str]] = {
    "Every": {
        "wholeTable": _dxf(fill="F2F2F2", border="7030A0"),
        "headerRow": _dxf(font="7030A0", bold=True),
        "selectionLabel": _dxf(font="C00000"),
        "timeLevel": _dxf(font="0070C0"),
        "periodLabel1": _dxf(font="00B050"),
        "periodLabel2": _dxf(font="7F6000"),
        "selectedTimeBlock": _dxf(fill="FFC000"),
        "unselectedTimeBlock": _dxf(fill="DDEBF7"),
        "selectedTimeBlockSpace": _dxf(fill="FFE699"),
    },
    "Chosen": {"selectedTimeBlock": _dxf(fill="FF0000")},
    "Nothing": {},
    "Header": {"headerRow": _dxf(font="00B050", italic=True)},
    "Whole": {"wholeTable": _dxf(fill="FCE4D6", border="C65911")},
}
"""Each custom timeline style by name: its elements' formats."""
MISSING = "NoSuchStyle"
"""A style name the workbook does not hold."""
ITEMS = {
    "slicers": tuple((name, 1) for name in SLICER_STYLES),
    "timelines": (("Header", 2), ("Whole", 2), ("Nothing", 2)),
    "timelines_items": (("Every", 2), ("Chosen", 2)),
    "timelines_saved": (("Every", 2), ("Chosen", 2)),
    "slicers_missing": ((MISSING, 1),),
    "timelines_missing": ((MISSING, 2),),
    "slicers_headless": (
        ("SlicerStyleLight1", 1),
        ("SlicerStyleLight1", 2),
        ("SlicerStyleDark2", 1),
    ),
}
"""Each window's (style, columns) or (style, level: 2 is months)."""


TIMELINE_DXFS = "{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}"
"""The extension of a timeline style's formats (``x15:dxfs``), as Excel saves one."""


def style_xml(
    text: str, kind: str, styles: dict[str, dict[str, str]] | None = None, saved: bool = False
) -> str:
    """``styles.xml`` with ``kind``'s custom styles (or ``styles``).

    Slicer styles as Excel saves them; a timeline style's own elements in the slicer styles'
    ``x14:dxfs`` as [MS-XLSX] describes them, or with ``saved`` in ``x15:dxfs`` as Excel saves
    them, each style's formats numbered from its last element to its first.
    """
    if styles is None:
        styles = SLICER_STYLES if kind == "slicers" else TIMELINE_STYLES
    table_dxfs: list[str] = []
    ext_dxfs: list[str] = []
    tables, own = [], []
    own_dxfs: list[str] = []  # timelines with saved: x15:dxfs
    for name, elements in styles.items():
        table = []
        items = []
        if saved and kind == "timelines":
            mine = [(e, d) for e, d in elements.items() if e not in TABLE_ELEMENTS]
            base = len(own_dxfs)
            own_dxfs += [d for _, d in reversed(mine)]
            items = [f'<x15:timelineStyleElement type="{e}" dxfId="{base + len(mine) - 1 - k}"/>'
                     for k, (e, _) in enumerate(mine)]  # fmt: skip
            elements = {e: d for e, d in elements.items() if e in TABLE_ELEMENTS}
        for element, dxf in elements.items():
            if element in TABLE_ELEMENTS:
                table.append(f'<tableStyleElement type="{element}" dxfId="{len(table_dxfs)}"/>')
                table_dxfs.append(dxf)
            else:
                prefix = (
                    "x14:slicerStyleElement" if kind == "slicers" else "x15:timelineStyleElement"
                )
                items.append(f'<{prefix} type="{element}" dxfId="{len(ext_dxfs)}"/>')
                ext_dxfs.append(dxf)
        tables.append(f'<tableStyle name="{name}" pivot="0" table="0" count="{len(table)}">'
                      f"{''.join(table)}</tableStyle>")  # fmt: skip
        # Excel refuses the workbook where a style's list of elements is present and empty
        prefix = "x14:slicerStyle" if kind == "slicers" else "x15:timelineStyle"
        listed = f"<{prefix}Elements>{''.join(items)}</{prefix}Elements>" if items else ""
        own.append(f'<{prefix} name="{name}">{listed}</{prefix}>')
    dxfs = f'<dxfs count="{len(table_dxfs)}">{"".join(table_dxfs)}</dxfs>'
    table_styles = (
        f'<tableStyles count="{len(tables)}" defaultTableStyle="TableStyleMedium9" '
        f'defaultPivotStyle="PivotStyleLight16">{"".join(tables)}</tableStyles>'
    )
    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
    extensions = (
        f'<ext uri="{{46F421CA-312F-682f-3DD2-61675219B42D}}" xmlns:x14="{x14}">'
        f'<x14:dxfs count="{len(ext_dxfs)}">{"".join(ext_dxfs)}</x14:dxfs></ext>'
    )
    if kind == "slicers":
        extensions += (f'<ext uri="{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}" xmlns:x14="{x14}">'
                       f'<x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1">{"".join(own)}'
                       "</x14:slicerStyles></ext>")  # fmt: skip
    else:
        if own_dxfs:
            listed = f'<x15:dxfs count="{len(own_dxfs)}">{"".join(own_dxfs)}</x15:dxfs>'
            extensions += f'<ext uri="{TIMELINE_DXFS}" xmlns:x15="{x15}">{listed}</ext>'
        extensions += (f'<ext uri="{{9260A510-F301-46a8-8635-F512D64BE5F5}}" xmlns:x15="{x15}">'
                       f'<x15:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1">'
                       f'{"".join(own)}</x15:timelineStyles></ext>')  # fmt: skip
    start = text.index("<tableStyles")
    end = text.index(">", start) + 1
    if not text[start:end].endswith("/>"):
        end = text.index("</tableStyles>", start) + len("</tableStyles>")
    text = text[:start] + dxfs + table_styles + text[end:]
    assert "<extLst" not in text
    assert "<dxfs" not in text[: text.index(dxfs)]
    return text.replace("</styleSheet>", f"<extLst>{extensions}</extLst></styleSheet>")


def kind_of(window: str) -> str:
    """``slicers`` or ``timelines``: what a window holds."""
    return window.split("_")[0]


def postprocess(window: str) -> Any:
    """Build a window as its kind's suite builds one, then write the custom styles."""
    kind = kind_of(window)
    module = slicers if kind == "slicers" else timelines
    build = module.postprocess(kind, ITEMS[window])

    own = SLICER_STYLES if kind == "slicers" else TIMELINE_STYLES
    styles = {name: own[name] for name, _ in ITEMS[window] if name in own}

    def edit(path: Path) -> None:
        build(path)
        if window == "slicers_headless":
            _rewrite(
                path, "xl/slicers/", lambda t: t.replace("<slicer ", '<slicer showCaption="0" ')
            )
        if not styles:
            return
        source = zipfile.ZipFile(io.BytesIO(path.read_bytes()))
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                part = source.read(info.filename)
                if info.filename == "xl/styles.xml":
                    part = style_xml(part.decode(), kind, styles, window == "timelines_saved")
                    part = part.encode()
                target.writestr(info, part)
        path.write_bytes(out.getvalue())

    return edit


def _rewrite(path: Path, prefix: str, change: Any) -> None:
    """Each part of the workbook under ``prefix`` changed by ``change`` on its text."""
    source = zipfile.ZipFile(io.BytesIO(path.read_bytes()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            part = source.read(info.filename)
            if info.filename.startswith(prefix) and info.filename.endswith(".xml"):
                part = change(part.decode()).encode()
            target.writestr(info, part)
    path.write_bytes(out.getvalue())


def fill(window: str) -> Any:
    kind = kind_of(window)
    return (slicers if kind == "slicers" else timelines).fill(kind)


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Each region as its kind's suite measures one."""
    module = slicers if kind_of(window) == "slicers" else timelines
    return module.measure(cap, window, ITEMS[window])


def refused(window: str, reason: str) -> dict[str, str]:
    """A window whose workbook Excel refused: its one row, Excel's own message.

    The Mac's message comes through AppleScript, after the script's path and place.
    """
    key = "slicer" if kind_of(window) == "slicers" else "timeline"
    message = reason.rpartition("execution error: ")[2].strip()
    return {"window": window, key: f"refused: {message}"}


def build(folder: Path) -> list[Path]:
    """The workbooks ``slicer_styles_<window>.xlsx`` in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"slicer_styles_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def run(windows: Any = ()) -> None:
    """Capture each window (or those named), then write the TSVs (needs Excel)."""
    from capture.screen.run import capture
    from capture.screen.session import ExcelError

    for window in windows or WINDOWS:
        try:
            capture(fill(window), cells=["A1", *preset_shapes.measured()],
                    out=BUILD_DIR / window, markers=MARKERS, zooms=ZOOMS,
                    name=f"slicer_styles_{window}", postprocess=postprocess(window))  # fmt: skip
        except ExcelError as error:
            (BUILD_DIR / window).mkdir(parents=True, exist_ok=True)
            (BUILD_DIR / window / "refused.txt").write_text(str(error), encoding="utf-8")
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write both TSVs."""
    from capture.screen.run import header, load

    for kind in SUITES:
        module = slicers if kind == "slicers" else timelines
        windows = [w for w in WINDOWS if kind_of(w) == kind and (BUILD_DIR / w).exists()]
        shown = [w for w in windows if not (BUILD_DIR / w / "refused.txt").exists()]
        first = header(BUILD_DIR / shown[0])
        records = []
        for window in windows:
            stop = BUILD_DIR / window / "refused.txt"
            if stop.exists():
                records.append(refused(window, stop.read_text(encoding="utf-8").strip()))
            else:
                records += [r for cap in load(BUILD_DIR / window) for r in measure(cap, window)]
        lines = [f"# {key}: {value}\n" for key, value in first.items()
                 if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
        lines.append(f"# suite: {SUITES[kind]}\n" + "\t".join(module.COLUMNS) + "\n")
        lines += ["\t".join(r.get(c, "") for c in module.COLUMNS) + "\n" for r in records]
        with (
            open(OUTPUTS[kind], "wb") as raw,
            gzip.GzipFile(fileobj=raw, mode="wb", mtime=0) as out,
        ):
            out.write("".join(lines).encode("utf-8"))
        print(f"{len(records)} rows written to {OUTPUTS[kind]}")


def main(argv: list[str]) -> int:
    args = cli.parse(
        argv,
        __doc__,
        {"build": cli.FOLDER, "run": cli.groups(WINDOWS, metavar="WINDOW"), "read": ()},
    )
    if args.action == "build":
        paths = build(args.folder)
        print(f"{len(paths)} workbooks in {args.folder}")
        return 0
    if args.action == "run":
        run(tuple(args.groups))
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
