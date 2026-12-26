"""The reader's detectors: what a workbook uses that sheetmosaic does not read yet.

A detector reports what a file **uses**, never what it merely contains: an element counts only
when it states something Excel draws differently from its default (a print area, not default
margins; a filter with a range, not an empty ``autoFilter``). Elements that draw nothing on the
sheet (margins, page setup, protection, validation, the selection) are never reported. Anything
the sheet holds that no rule names is reported as unrecognized, so a feature nobody listed is
not dropped silently either. A feature counts as used when the file sets it to something other
than its default; ``ARCHITECTURE.md`` lists the rules.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field
from typing import Any

import xlio

from sheetmosaic._model import CellRange
from sheetmosaic._notices import Collector, Outcome, Reason
from sheetmosaic._package import LimitError, transitional
from sheetmosaic._read_controls import KINDS as CONTROL_KINDS
from sheetmosaic._read_pictures import undrawn_shapes, unread_diagrams
from sheetmosaic._shape_theme import NO_THEME, ShapeTheme
from sheetmosaic._style import Code

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_NOT_READ = "urn:xlio:not-read"
"""The namespace of the elements xlio lists for what a binary workbook holds and it does not read:
each gives the path an xlsx file has the thing at (``path``) and how many (``count``)."""
_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main"

# What each reader code reports: outcome, reason, and what is drawn instead (or why not).
CODES: dict[str, tuple[Outcome, Reason, str]] = {
    "text.phonetic": ("omitted", "not_implemented", ""),
    "font.cut": ("approximated", "file", "drawn in Excel's font for fonts past its font table"),
    "style.row_column": (
        "omitted",
        "not_implemented",
        "fills and borders of whole rows and columns, on cells the file has no element for",
    ),
    "view.right_to_left": ("approximated", "not_implemented", "drawn left to right"),
    "view.formulas": (
        "approximated",
        "not_implemented",
        "values are shown; Excel shows the formulas",
    ),
    "view.page_layout": ("approximated", "not_implemented", "drawn as the Normal view"),
    "view.panes": ("omitted", "not_implemented", ""),
    "cf": ("omitted", "not_implemented", ""),
    "slicer.unread": ("omitted", "not_implemented", "its part could not be read"),
    "timeline.unread": ("omitted", "not_implemented", "its part could not be read"),
    "drawing.picture": ("omitted", "not_implemented", ""),
    "drawing.chart": ("omitted", "not_implemented", ""),
    "drawing.shape": ("omitted", "not_implemented", ""),
    "drawing.other": ("omitted", "not_implemented", ""),
    "drawing.ole": ("omitted", "not_implemented", ""),
    "picture.background": ("omitted", "not_implemented", ""),
    "sheet.tab_color": (
        "omitted",
        "option",
        "drawn only on the HTML workbook page (sheetmosaic.render_workbook)",
    ),
    "sheet.hidden": ("omitted", "option", "drawn only with hidden_sheets=True"),
    "sheet.chartsheet": ("omitted", "not_implemented", ""),
    "sheet.dialogsheet": (
        "omitted",
        "not_implemented",
        "a legacy form: its frame and controls are not drawn",
    ),
    "sheet.macrosheet": (
        "approximated",
        "not_implemented",
        "shown as a worksheet; its formulas are Excel 4.0 macros",
    ),
    "sheet.unknown_element": ("omitted", "not_implemented", ""),
    "sheet.unknown_extension": ("omitted", "not_implemented", ""),
}

# Children of a sheet that draw nothing on it, or that are drawn through another element
# (`sortState`, through the filter buttons' arrows, §4.19): never reported.
_SILENT = frozenset(
    {
        "dimension",
        "sheetCalcPr",
        "sheetProtection",
        "protectedRanges",
        "scenarios",
        "sortState",
        "dataConsolidate",
        "customSheetViews",
        "phoneticPr",
        "dataValidations",
        "printOptions",
        "pageMargins",
        "pageSetup",
        "headerFooter",
        "customProperties",
        "cellWatches",
        "ignoredErrors",
        "smartTags",
        "webPublishItems",
        "legacyDrawingHF",
        "drawingHF",
    }
)
# sheetPr and sheetViews are also checked below.
_READ = frozenset(
    {
        "sheetPr", "sheetViews", "sheetFormatPr", "cols", "mergeCells", "hyperlinks", "sheetData",
        "rowBreaks", "colBreaks", "autoFilter", "tableParts",
    }
)  # fmt: skip
"""Children the model reads. Page breaks are read and, like the print area, not reported: Excel's
Normal view draws neither, so a sheet with them is shown as Excel shows it (§4.18)."""

# Sheet extension URIs. Conditional formatting's is compared exactly, as Excel does (captured:
# lower-case "407d"; the upper-case form printed in [MS-XLSX] is ignored by Excel). The others
# are matched ignoring case (unverified), so that none is missed: the suite extensions settles
# none of them, as Excel 16.115 read none of its extensions even under their exact URIs.
_CF_URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
_URIS_ANY_CASE: dict[str, str | None] = {
    "{05C60535-1F16-4FD2-B633-F4F36F0B64E0}": None,  # read and drawn (Sheet.sparkline_groups)
    # read and drawn (Sheet.slicers, Sheet.timelines): an entry whose part is missing is reported
    "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}": "slicer.unread",
    "{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}": "slicer.unread",
    "{7E03D99C-DC04-49D9-9315-930204A7B6E9}": "timeline.unread",
    # These draw nothing on the sheet (validation, protected ranges, ignored errors) or are
    # drawn through the drawing part (web extensions).
    "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}": None,
    "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}": None,
    "{01252117-D84E-4E92-8308-4BE1C098FCBB}": None,
    "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}": None,
    # Excel for Mac 2011's page layout view state, <mx:PLV Mode OnePage WScale> in the namespace
    # http://schemas.microsoft.com/office/mac/excel/2008/main, under either URI. The sheet view's
    # own view="pageLayout" says the same (view.page_layout); that Excel ignores PLV where the
    # two disagree is unverified (no capture in this repository yet).
    "{64002731-A6B0-56B0-2670-7721B7C09600}": None,
    "HTTP://SCHEMAS.MICROSOFT.COM/OFFICE/MAC/EXCEL/2008/MAIN": None,
}

_OBJECT_TYPE = re.compile(rb'ObjectType\s*=\s*"([A-Za-z]+)"')


@dataclass(frozen=True, slots=True)
class WorkbookInfo:
    """What the workbook part says about its sheets."""

    kinds: dict[str, str] = field(default_factory=dict)
    """Sheet name → ``worksheet``, ``chartsheet``, ``dialogsheet`` or ``macrosheet``."""
    show_objects: str = "all"


def _related(parts: xlio.Parts, part: str) -> list[tuple[str, str, str, bool]]:
    """A part's relationships as (id, type, target, external); targets resolved to part names."""
    return [
        (r.id, r.type, r.target if r.external else (r.target_part or ""), r.external)
        for r in parts.relationships(part)
    ]


def workbook_info(book: xlio.Workbook) -> WorkbookInfo:
    """The sheets' kinds and ``showObjects``, from xlio: a binary workbook has them as well."""
    kinds: dict[str, str] = {}
    for sheet in book:  # of two sheets of one name the first, as ``Book.sheets`` lists them
        kinds.setdefault(sheet.name, "worksheet" if sheet.kind == "other" else sheet.kind)
    return WorkbookInfo(kinds, book.properties.show_objects)


def book_notices(collector: Collector, info: WorkbookInfo) -> None:
    """Workbook-level notices: sheets that cannot be shown as worksheets."""
    for name, kind in info.kinds.items():
        if kind == "chartsheet":
            _report(collector, "sheet.chartsheet", context={"sheet": name}, detail=f"{name!r}")
        elif kind == "dialogsheet":
            _, _, how = CODES["sheet.dialogsheet"]
            detail = f"{name!r}, {how}"
            _report(collector, "sheet.dialogsheet", context={"sheet": name}, detail=detail)


def hidden_sheets(collector: Collector, names: list[str], very_hidden: int) -> None:
    """The workbook-level notice for hidden sheets a workbook page leaves out."""
    _, _, how = CODES["sheet.hidden"]
    detail = f"{very_hidden} of them very hidden; {how}" if very_hidden else how
    context: dict[str, str | int | float] = {"very_hidden": very_hidden}
    _report(collector, "sheet.hidden", count=len(names), detail=detail, context=context)


def visible_style(styles: Any, index: int) -> bool:
    """Whether a row or column style draws on empty cells: a fill or a border side.

    ``styles`` is the workbook's ``xlio.Styles``.
    """
    formats = styles.cell_formats
    if not 0 <= index < len(formats):
        return False
    fill = formats[index].fill
    if fill is not None and getattr(fill, "pattern", "gradient") not in (None, "none"):
        return True
    border = formats[index].border
    sides = ("left", "right", "top", "bottom")
    return border is not None and any(
        getattr(getattr(border, s, None), "style", None) not in (None, "none") for s in sides
    )


@dataclass(slots=True)
class SheetContext:
    """What a sheet's rules need besides the element: the package and what was found so far."""

    collector: Collector
    parts: xlio.Parts
    rels: dict[str, tuple[str, str, bool]]
    objects: bool
    """Whether the sheet shows its objects: Excel for Mac shows none under ``showObjects="none"``,
    Excel for Windows shows them under every ``showObjects`` (captured, ``drawing_layers``)."""
    file: str = "the workbook"
    """What a notice calls the file (``file_kind``)."""


Rule = Callable[[SheetContext, ET.Element], None]
"""Reports what one child of the sheet uses."""

RULES: dict[str, Rule] = {}
"""Rules by a sheet child's local name (in the main namespace). A child with no rule, and not
silent or read, is reported as unrecognized. A feature that comes to be drawn replaces its rule."""


def rule(*names: str) -> Callable[[Rule], Rule]:
    """Register a rule for sheet children with these local names."""

    def register(function: Rule) -> Rule:
        for name in names:
            RULES[name] = function
        return function

    return register


# The worksheet's children in the schema's order (CT_Worksheet), which a valid file follows: the
# rules run in this order, so notices come in the order of the file's elements.
_ORDER = {
    name: i
    for i, name in enumerate(
        [
            "sheetPr",
            "dimension",
            "sheetViews",
            "sheetFormatPr",
            "cols",
            "sheetData",
            "sheetCalcPr",
            "sheetProtection",
            "protectedRanges",
            "scenarios",
            "autoFilter",
            "sortState",
            "dataConsolidate",
            "customSheetViews",
            "mergeCells",
            "phoneticPr",
            "conditionalFormatting",
            "dataValidations",
            "hyperlinks",
            "printOptions",
            "pageMargins",
            "pageSetup",
            "headerFooter",
            "rowBreaks",
            "colBreaks",
            "customProperties",
            "cellWatches",
            "ignoredErrors",
            "smartTags",
            "drawing",
            "legacyDrawing",
            "legacyDrawingHF",
            "drawingHF",
            "picture",
            "oleObjects",
            "controls",
            "webPublishItems",
            "tableParts",
            "extLst",
        ]
    )
}
# Children whose rule reads a relationship: found through the sheet's relationships, wherever
# the element stands (an ``mc:AlternateContent`` included), so an unwrapped one is not run again.
_BY_RELATIONSHIP = frozenset({"drawing", "legacyDrawing", "picture", "tableParts"})


def sheet_notices(
    collector: Collector,
    parts: xlio.Parts,
    sheet: xlio.Sheet,
    info: WorkbookInfo,
    name: str,
    ref: CellRange | None,
    max_vml_bytes: int,
    objects: bool = True,
    theme: ShapeTheme = NO_THEME,
    file: str = "the workbook",
) -> None:
    """Report what one sheet uses at sheet level and from its other parts.

    What xlio models is read from its models, the rest from ``Sheet.unparsed``; the rules run
    in the schema's order of the elements. ``ref`` is the range the caller asked for, ``None``
    when the caller gave none, ``file`` what a notice calls the file. Notes are counted by the
    census (``_pass_notes.presence``).
    """
    if info.kinds.get(name) == "macrosheet":
        _report(collector, "sheet.macrosheet")
    part = sheet.part
    context = SheetContext(
        collector,
        parts,
        {rid: (kind, target, external) for rid, kind, target, external in _related(parts, part)},
        objects,
        file,
    )
    steps: list[tuple[int, Callable[[], None]]] = []

    def at(local: str, step: Callable[[], None]) -> None:
        steps.append((_ORDER.get(local, len(_ORDER)), step))

    def run(rule: Rule, element: ET.Element) -> Callable[[], None]:
        return lambda: rule(context, element)

    def unknown(local: str, element: str) -> Callable[[], None]:
        return lambda: _report(
            collector, "sheet.unknown_element", detail=f"<{local}>", context={"element": element}
        )

    properties = sheet.properties.source
    if properties is not None:
        at("sheetPr", run(_sheet_properties, properties))
    views = sheet.views
    if views and views[0].source is not None:
        view = views[0].source
        at("sheetViews", lambda: _view(collector, view))
    for found in sheet.conditional_formats:
        if not found.extension and found.source is not None:
            at("conditionalFormatting", run(_conditional, found.source))
    hf = {
        item.element.get(f"{{{_REL}}}id")
        for item in sheet.unparsed
        if item.path == "worksheet/legacyDrawingHF"
    }
    related = [r for r in sheet.relationships if not r.external and r.target_part]
    drawing = next((r for r in related if r.type.endswith("/drawing")), None)
    if drawing is not None and context.objects:
        target = drawing.target_part or ""
        at("drawing", lambda: _drawing(collector, parts, target, sheet, theme))
    vml = next((r for r in related if r.type.endswith("/vmlDrawing") and r.id not in hf), None)
    if vml is not None and context.objects:
        target_vml = vml.target_part or ""
        at("legacyDrawing", lambda: _vml(collector, parts, target_vml, max_vml_bytes, sheet))
    if sheet.background is not None:
        at("picture", lambda: _report(collector, "picture.background"))
    for item in sheet.unparsed:
        if item.path.count("/") != 1:
            continue  # inside a modeled element: read or ignored with it
        for child in _children((item.element,)):
            local, namespace = _local(child)
            if namespace == _NOT_READ:
                at(local, run(_not_read, child))
            elif namespace != _MAIN:
                at(local, unknown(local, child.tag))
            elif local in _BY_RELATIONSHIP:
                continue
            elif local in RULES:
                at(local, run(RULES[local], child))
            elif local not in _SILENT and local not in _READ:
                at(local, unknown(local, local))
    if sheet.extensions:
        elements = [e.element for e in sheet.extensions]
        at("extLst", lambda: _extensions(context, elements))
    for _, step in sorted(steps, key=lambda s: s[0]):
        step()


@rule("sheetPr")
def _sheet_properties(context: SheetContext, child: ET.Element) -> None:
    tab = child.find(f"{{{_MAIN}}}tabColor")
    if tab is not None and not _true(tab.get("auto")) and tab.attrib:
        _report(context.collector, "sheet.tab_color")


@rule("sheetViews")
def _sheet_views(context: SheetContext, child: ET.Element) -> None:
    view = child.find(f"{{{_MAIN}}}sheetView")
    if view is not None:
        _view(context.collector, view)


@rule("conditionalFormatting")
def _conditional(context: SheetContext, child: ET.Element) -> None:
    # A rule of a type Excel knows is reported by the layout where it cannot be computed
    # (§4.21); one of another type is left out, reported here.
    _unknown_rules(context.collector, child.iter(f"{{{_MAIN}}}cfRule"))


def _unknown_rules(collector: Collector, rules: Iterable[ET.Element]) -> None:
    """Report the rules of a type Excel does not know, with the types' names."""
    from sheetmosaic._read_conditional import TYPES

    unknown = [r.get("type") or "" for r in rules if r.get("type") not in TYPES]
    if unknown:
        names = ", ".join(sorted(set(unknown))) or "(none)"
        _report(collector, "cf", count=len(unknown), context={"types": names})


@rule("oleObjects", "controls")
def _embedded(context: SheetContext, child: ET.Element) -> None:
    """Embedded objects; form controls are read (``Sheet.controls``) and counted by the census."""
    if _local(child)[0] != "oleObjects":
        return
    count = sum(1 for e in child.iter() if _local(e)[0] == "oleObject")
    if count and context.objects:
        _report(context.collector, "drawing.ole", count=count)


def unread_formulas(sheet: xlio.Sheet, ref: CellRange) -> tuple[list[CellRange], int]:
    """The cells of ``ref`` whose formulas xlio could not read, so that they hold values alone.

    With them, how many more there are that xlio counts without their places.
    """
    cells: list[CellRange] = []
    more = 0
    for item in sheet.unparsed:
        if item.path != "worksheet/sheetData/row/c/f" or _local(item.element)[1] != _NOT_READ:
            continue
        listed = [CellRange.parse(r) for r in item.element.get("sqref", "").split()]
        more += max(0, _count(item.element) - sum(r.rows * r.columns for r in listed))
        cells += filter(None, (_common(r, ref) for r in listed))
    return cells, more


def _common(a: CellRange, b: CellRange) -> CellRange | None:
    low = max(a.min_row, b.min_row), max(a.min_col, b.min_col)
    high = min(a.max_row, b.max_row), min(a.max_col, b.max_col)
    return CellRange(*low, *high) if low[0] <= high[0] and low[1] <= high[1] else None


def _count(element: ET.Element) -> int:
    text = element.get("count", "1")
    return int(text) if text.isascii() and text.isdigit() else 1


def file_kind(book: xlio.Workbook) -> str:
    """What a notice calls the file: a kind xlio reads and this does not know has no name here."""
    return "a binary workbook" if book.format == "xlsb" else "the workbook"


def _not_read(context: SheetContext, child: ET.Element) -> None:
    """What a binary sheet holds unread, reported where an xlsx file's own element is.

    A related part of a kind of its own (a query's) is as silent as in an xlsx file.
    """
    local, count = _local(child)[0], _count(child)
    if local == "oleObjects":
        if context.objects:
            _report(context.collector, "drawing.ole", count=count)
    elif local == "extLst":
        uri, record = child.get("uri"), child.get("record")
        if uri is not None:  # as the extension of an xlsx file: silent where that is
            if _URIS_ANY_CASE.get(uri.upper(), "unknown") is not None:
                _report(context.collector, "sheet.unknown_extension", count=count, detail=uri,
                        context={"uri": uri})  # fmt: skip
        else:
            first = f"its first record of type {record}, " if record else ""
            _report(context.collector, "sheet.unknown_extension", count=count,
                    detail=f"{first}in {context.file}",
                    context={"record": record} if record else None)  # fmt: skip
    elif local == "record":
        _report(context.collector, "sheet.unknown_element", count=count,
                detail=f"records of {context.file}")  # fmt: skip


@rule("extLst")
def _extension_list(context: SheetContext, child: ET.Element) -> None:
    _extensions(context, child)


def _report(
    collector: Collector,
    code: str,
    *,
    count: int = 1,
    detail: str = "",
    context: dict[str, str | int | float] | None = None,
    row: int | None = None,
    column: int | None = None,
    cells: CellRange | None = None,
) -> None:
    outcome, reason, how = CODES[code]
    collector.add(
        code,
        outcome,
        reason,
        count=count,
        detail=detail or how,
        context=context,
        row=row,
        column=column,
        cells=cells,
    )


def report_cells(collector: Collector, code: str, cells: Iterable[CellRange]) -> None:
    """Report a cell-level code over ranges."""
    for cell_range in cells:
        _report(collector, code, cells=cell_range)


def report_style(collector: Collector, code: Code, row: int, column: int) -> None:
    """Report one style finding at a cell."""
    name, detail, context = code
    _report(collector, name, detail=detail, context=dict(context), row=row, column=column)


def _view(collector: Collector, view: ET.Element) -> None:
    if _true(view.get("rightToLeft")):
        _report(collector, "view.right_to_left")
    if _true(view.get("showFormulas")):
        _report(collector, "view.formulas")
    if view.get("view") in ("pageLayout", "pageBreakPreview"):
        _report(collector, "view.page_layout", context={"view": view.get("view", "")})
    pane = view.find(f"{{{_MAIN}}}pane")
    if pane is not None:
        state = pane.get("state", "split")
        # A frozen pane is drawn (HTML) or, like printing, has nothing to show (§4.18).
        if state not in ("frozen", "frozenSplit") and (
            _number(pane.get("xSplit")) or _number(pane.get("ySplit"))
        ):
            _report(collector, "view.panes", context={"state": state})


def _extensions(context: SheetContext, ext_list: Iterable[ET.Element]) -> None:
    collector = context.collector
    for ext in ext_list:
        if _local(ext)[0] != "ext":
            continue
        uri = ext.get("uri", "")
        if uri == _CF_URI:
            _unknown_rules(collector, [e for e in ext.iter() if _local(e)[0] == "cfRule"])
        elif uri.upper() == _CF_URI.upper():
            continue  # Excel ignores the extension unless its URI matches exactly (captured)
        elif uri.upper() in _URIS_ANY_CASE:
            code = _URIS_ANY_CASE[uri.upper()]
            if code in ("slicer.unread", "timeline.unread"):
                unread = _unread_views(context, ext)
                if unread:
                    _report(collector, code, count=unread)
            elif code is not None:
                _report(collector, code)
        else:
            _report(collector, "sheet.unknown_extension", detail=uri, context={"uri": uri})


def _unread_views(context: SheetContext, ext: ET.Element) -> int:
    """The slicers or timelines an extension lists whose part the reader cannot reach.

    An entry whose relationship leads to no part counts, and one where the extension lists none.
    """
    entries = [e for e in ext.iter() if _local(e)[0] in ("slicer", "timelineRef")]
    if not entries:
        return 1
    missing = 0
    for entry in entries:
        found = context.rels.get(entry.get(f"{{{_REL}}}id", ""))
        if found is None or found[2] or found[1] not in context.parts:
            missing += 1
    return missing


def _drawing(
    collector: Collector, parts: xlio.Parts, part: str, sheet: xlio.Sheet, theme: ShapeTheme
) -> None:
    try:
        root = ET.fromstring(transitional(parts.read(part)))
    except (KeyError, ET.ParseError):
        return
    counts: dict[str, int] = {}
    for anchor in root:
        for item in _children(list(anchor)):
            _drawn(item, counts)
    shapes = undrawn_shapes(sheet.drawing, theme)  # as the reader reads them, through xlio
    if shapes:
        counts["drawing.shape"] = shapes
    diagrams = unread_diagrams(sheet.drawing)
    if diagrams:
        counts["drawing.other"] = counts.get("drawing.other", 0) + diagrams
    for code, count in counts.items():
        _report(collector, code, count=count)


def _drawn(item: ET.Element, counts: dict[str, int], placed: bool = True) -> None:
    """Count a drawn object's code, if the reader does not read and place it.

    A picture is read and placed (``Sheet.pictures``), in a group too; but not a group's member
    without a frame (``placed`` false: no ``a:xfrm`` of its own, or a group of no child
    extent), which is reported. Shapes and connectors are counted from xlio's objects, as the
    reader reads them (``_read_pictures.undrawn_shapes``).
    """
    local = _local(item)[0]
    code = None
    if local == "pic":
        code = None if placed else "drawing.picture"
    elif local == "graphicFrame":
        data = item.find(f".//{{{_DRAWING}}}graphicData")
        uri = data.get("uri", "") if data is not None else ""
        if uri.endswith("/chart") or "chartex" in uri:
            code = None  # read (Sheet.charts); one not drawn is reported by the reader
        elif uri.endswith("/slicer") or uri.endswith("/timeslicer"):
            code = None  # read (Sheet.slicers, Sheet.timelines)
        elif uri.endswith("/diagram") and _has_ids(data):
            code = None  # its saved drawing's shapes read, else counted from xlio's objects
        else:
            code = "drawing.other"
    elif local in ("sp", "cxnSp"):
        code = None  # counted from xlio's objects
    elif local == "grpSp":
        extent = _xfrm(item, "chExt", "cx", "cy")
        spread = extent is not None and extent[0] > 0 and extent[1] > 0
        for child in _children(list(item)):
            framed = _xfrm(child, "ext", "cx", "cy") is not None
            _drawn(child, counts, placed and spread and framed)
    elif local in ("contentPart",):
        code = "drawing.other"
    if code:
        counts[code] = counts.get(code, 0) + 1


def _has_ids(data: ET.Element | None) -> bool:
    """Whether a diagram's graphic data names its parts (``dgm:relIds``)."""
    return data is not None and any(_local(c)[0] == "relIds" for c in data)


def _xfrm(item: ET.Element, name: str, x: str, y: str) -> tuple[float, float] | None:
    """The ``name`` child (``ext``, ``chExt``) of an object's own ``a:xfrm``, else ``None``."""
    for properties in item:
        if _local(properties)[0] not in ("spPr", "grpSpPr"):
            continue
        for xfrm in properties:
            if _local(xfrm)[0] != "xfrm":
                continue
            for child in xfrm:
                if _local(child)[0] == name:
                    try:
                        return float(child.get(x, "")), float(child.get(y, ""))
                    except ValueError:
                        return None
    return None


def _vml(collector: Collector, parts: xlio.Parts, part: str, limit: int, sheet: Any = None) -> None:
    """Form controls of a legacy (VML) drawing the reader does not read, as ``drawing.other``.

    An edit box, a dialog's frame; notes are reported from the comments part, and the controls
    read are counted by the census (``control``).

    VML is often not well-formed XML, so it is searched, not parsed. A part over ``limit``
    bytes is refused before it is read, as xlio refuses it when it reads notes' boxes.
    """
    try:
        if parts.size(part) > limit:
            raise LimitError(f"{part}: more than the limit of {limit} bytes of VML")
        data = parts.read(part)
    except KeyError:
        return
    read = {k.encode() for k in CONTROL_KINDS}
    found = [kind for kind in _OBJECT_TYPE.findall(data) if kind != b"Note"]
    others = sum(1 for kind in found if kind not in read)
    # a control of a kind the reader reads, in a VML element xlio does not read (Excel for Mac
    # writes a drop-down it adds by script as a v:rect): counted, so that none goes unreported
    vml = getattr(sheet, "legacy_drawing", None) if sheet is not None else None
    taken = sum(
        1 for v in (vml.shapes if vml is not None else ()) if v.object_type in CONTROL_KINDS
    )
    others += max(sum(1 for kind in found if kind in read) - taken, 0)
    if others:
        _report(collector, "drawing.other", count=others)


def _children(elements: Iterable[ET.Element]) -> Iterator[ET.Element]:
    """Elements, with an ``mc:AlternateContent`` replaced by its first choice's children."""
    for element in elements:
        if element.tag == f"{{{_MC}}}AlternateContent":
            choice = element.find(f"{{{_MC}}}Choice")
            if choice is not None:
                yield from _children(list(choice))
        else:
            yield element


def _local(element: ET.Element) -> tuple[str, str]:
    """(local name, namespace) of an element."""
    tag = element.tag
    if tag.startswith("{"):
        namespace, _, local = tag[1:].partition("}")
        return local, namespace
    return tag, ""


def _true(value: str | None) -> bool:
    return value in ("1", "true")


def _number(value: str | None) -> bool:
    try:
        return bool(value) and float(value or 0) > 0
    except ValueError:
        return False
