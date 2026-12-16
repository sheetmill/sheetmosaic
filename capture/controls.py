"""Capture how Excel draws form controls, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run controls
    uv run --group capture python -m capture.controls read      # the saved captures again
    uv run --group capture python -m capture.controls build PATH  # the workbooks only

Controls are VML shapes placed by their anchor, as note boxes are (ARCHITECTURE.md §4.23). Seven
workbooks (the windows), one control a case, in a scan region of 6
columns by 10 rows, the control from the region's second column and row:

- ``kinds``: each control in each state at two sizes, written as VML only (``x:ClientData``,
  as Excel 2007 wrote them): a button, check boxes unchecked, checked and mixed (and flat),
  option buttons, drop-downs with and without a selection, list boxes of one and of several
  selected items, group boxes and labels;
- ``values``: spinners and scroll bars (vertical at three values, horizontal), controls whose
  linked cell disagrees with their stored state, and controls over a hidden row;
- ``props``: controls with a ``ctrlProps`` part and an entry in the sheet's ``<controls>`` as
  Excel 2010 and later write them, whose properties disagree with their VML copy, and one whose
  entry's anchor disagrees with the VML anchor;
- ``lists``: list boxes from the form the suite writes to the one Excel saves (``x:LCT``, the
  values ``Val`` to ``Dx``, a properties part and an entry in the drawing part, as in a list box
  Excel saved), and a button and a check box between two rectangles in the drawing part's order;
- ``made``: the list box and drop-down Excel itself added by script
  (``capture/excel_made_controls.py``, ``tests/files/excel_controls.xlsx``), their parts as
  Excel saved them moved into the window's workbook: one region holds both;
- ``items`` and ``items_more``: list boxes written as Excel wrote the one it added (``made``),
  each with one thing changed (``Max``, ``Page``, the flat look in the VML and in the
  properties part, the fill and line, the properties part, the selection, the scrolled value,
  the height), and the suite's own form with Excel's ``Page``, ``Max`` or flat look added.

Each region is kept whole: every row of device pixels, run-length encoded (``FFFFFF*12``), so
that what a control looks like can be read from the capture again without Excel. ``read``
writes ``tests/captures/controls.tsv.gz``.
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

from capture import cli, xmlform
from capture.shape_text import region

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "controls"
OUTPUT = ROOT / "tests" / "captures" / "controls.tsv.gz"
ZOOMS = (100,)
MARKERS = ("A1", "AJ48")
COLUMNS = ("window", "case", "region", "start", "row", "colors")
WINDOWS = ("kinds", "values", "props", "lists", "made", "items", "items_more")
LINKS = "AN"
"""The column of the linked cells, past the measured area."""
ITEMS = ("one", "two", "three", "four", "five")
"""The items of every drop-down and list box, in ``AO1:AO5``."""

_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
_REL_CTRL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

Size = tuple[int, int, int, int]
"""A control's extent from its first cell: columns and pixels past them, rows and pixels."""

SIZES: dict[str, tuple[Size, Size]] = {
    "Button": ((1, 32, 1, 14), (3, 0, 3, 0)),
    "Checkbox": ((1, 32, 1, 3), (3, 0, 2, 0)),
    "Radio": ((1, 32, 1, 3), (3, 0, 2, 0)),
    "Drop": ((1, 32, 1, 0), (3, 0, 1, 10)),
    "List": ((1, 32, 4, 0), (3, 0, 6, 0)),
    "Spin": ((0, 24, 2, 0), (0, 48, 4, 0)),
    "Scroll": ((0, 24, 4, 0), (0, 48, 6, 0)),
    "GBox": ((2, 0, 3, 0), (3, 32, 6, 0)),
    "Label": ((1, 32, 1, 0), (3, 0, 2, 0)),
}
"""Each kind's small and large size (``Size``), Excel's inserted sizes and about twice them."""
_HORIZONTAL: Size = (2, 0, 0, 24)

_TEXT = {
    "Button": "Press",
    "Checkbox": "Check",
    "Radio": "Option",
    "GBox": "Group",
    "Label": "A label",
}


@dataclass(frozen=True)
class Case:
    """One control.

    Attributes:
        window: The workbook it is in.
        name: The case's name.
        kind: The VML object type (``Checkbox``, ``Drop``, ...).
        client: The client data after the anchor, as VML holds it.
        size: Its extent (``Size``).
        link: The linked cell's value, or ``None`` for no link.
        props: The ``ctrlProps`` part's attributes, or ``None`` for VML only.
        moved: Where the ``<controls>`` entry's anchor lies from the VML one: columns and rows.
        text: The text box's markup, or ``""`` for the kind's caption.
        drawn: It has an entry in the drawing part, as Excel saves a control.
        between: It lies between two rectangles in the drawing part's order (``BETWEEN``).
        look: The VML shape's fill and line attributes, or ``None`` for none
            (``filled="f" stroked="f"``, the suite's own form).
        autos: The client data says ``AutoFill`` and ``AutoLine`` are off, as the suite writes
            them (Excel's own list box says neither).
    """

    window: str
    name: str
    kind: str
    client: str = ""
    size: Size | None = None
    link: object = None
    props: dict[str, str] | None = None
    moved: tuple[int, int] = (0, 0)
    text: str = ""
    drawn: bool = False
    between: bool = False
    look: str | None = None
    autos: bool = True


def _sel(item: int) -> str:
    return f"<x:Sel>{item}</x:Sel>" if item else ""


_RANGE = "<x:FmlaRange>$AO$1:$AO$5</x:FmlaRange>"
_CENTERED = "<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign>"


def _cases() -> list[Case]:
    found: list[Case] = []

    def add(window: str, name: str, kind: str, client: str = "", large: bool = False,
            **more: Any) -> None:  # fmt: skip
        size = more.pop("size", None) or SIZES[kind][large]
        found.append(Case(window, name, kind, client, size, **more))

    k = "kinds"
    add(
        k,
        "button",
        "Button",
        _CENTERED,
    )
    add(
        k,
        "button large",
        "Button",
        _CENTERED,
        True,
    )
    add(k, "check unchecked", "Checkbox")
    add(k, "check checked", "Checkbox", "<x:Checked>1</x:Checked>")
    add(k, "check mixed", "Checkbox", "<x:Checked>2</x:Checked>")
    add(k, "check checked large", "Checkbox", "<x:Checked>1</x:Checked>", True)
    add(k, "check flat", "Checkbox", "<x:Checked>1</x:Checked><x:NoThreeD/>")
    add(k, "radio unchecked", "Radio")
    add(k, "radio checked", "Radio", "<x:Checked>1</x:Checked>")
    add(k, "radio checked large", "Radio", "<x:Checked>1</x:Checked>", True)
    add(k, "drop third", "Drop", _RANGE + _sel(3) + "<x:DropLines>8</x:DropLines>")
    add(k, "drop third large", "Drop", _RANGE + _sel(3) + "<x:DropLines>8</x:DropLines>", True)
    add(k, "drop none", "Drop", _RANGE + "<x:DropLines>8</x:DropLines>")
    add(k, "list second", "List", _RANGE + _sel(2) + "<x:SelType>Single</x:SelType>")
    add(k, "list second large", "List", _RANGE + _sel(2) + "<x:SelType>Single</x:SelType>", True)
    add(
        k,
        "list first and third",
        "List",
        _RANGE + "<x:SelType>Multi</x:SelType><x:MultiSel>1,3</x:MultiSel>",
    )
    add(k, "group", "GBox")
    add(k, "group large", "GBox", "", True)
    add(k, "label", "Label")
    add(k, "label large", "Label", "", True)

    v = "values"
    spin = "<x:Val>5</x:Val><x:Min>0</x:Min><x:Max>10</x:Max><x:Inc>1</x:Inc>"
    add(v, "spin", "Spin", spin)
    add(v, "spin large", "Spin", spin, True)

    def scroll(value: int, horizontal: bool = False) -> str:
        return (f"<x:Val>{value}</x:Val><x:Min>0</x:Min><x:Max>100</x:Max><x:Inc>1</x:Inc>"
                f"<x:Page>10</x:Page>{'<x:Horiz/>' if horizontal else ''}")  # fmt: skip

    add(v, "scroll 30", "Scroll", scroll(30))
    add(v, "scroll 30 large", "Scroll", scroll(30), True)
    add(v, "scroll 0", "Scroll", scroll(0))
    add(v, "scroll 100", "Scroll", scroll(100))
    add(v, "scroll across", "Scroll", scroll(30, True), size=_HORIZONTAL)
    add(v, "check checked, link false", "Checkbox", "<x:Checked>1</x:Checked>", link=False)
    add(v, "check unchecked, link true", "Checkbox", "", link=True)
    add(
        v,
        "drop third, link first",
        "Drop",
        _RANGE + _sel(3) + "<x:DropLines>8</x:DropLines>",
        link=1,
    )
    add(v, "scroll 30, link 80", "Scroll", scroll(30), link=80)
    add(
        v,
        "list second, link fourth",
        "List",
        _RANGE + _sel(2) + "<x:SelType>Single</x:SelType>",
        link=4,
    )
    add(v, "spin 5, link 8", "Spin", spin, link=8)
    add(v, "radio flat", "Radio", "<x:Checked>1</x:Checked><x:NoThreeD/>")
    add(v, "button in two fonts", "Button",
        _CENTERED, True,
        text='<div style=\'text-align:center\'><font face="Calibri" size="220" color="#000000">'
             'Press </font><font face="Arial" size="280" color="#FF0000"><b>here</b></font>'
             "</div>")  # fmt: skip

    add(v, "check over a hidden row", "Checkbox", "<x:Checked>1</x:Checked>", size=(1, 32, 3, 0))
    add(
        v,
        "button over a hidden row",
        "Button",
        _CENTERED,
        size=(1, 32, 3, 0),
    )
    p = "props"
    add(
        p,
        "check: VML unchecked, properties checked",
        "Checkbox",
        props={"objectType": "CheckBox", "checked": "Checked", "lockText": "1"},
    )
    add(
        p,
        "check: VML checked, properties unchecked",
        "Checkbox",
        "<x:Checked>1</x:Checked>",
        props={"objectType": "CheckBox", "lockText": "1"},
    )
    add(
        p,
        "drop: VML second, properties fourth",
        "Drop",
        _RANGE + _sel(2) + "<x:DropLines>8</x:DropLines>",
        props={
            "objectType": "Drop",
            "dropStyle": "combo",
            "dx": "16",
            "fmlaRange": "$AO$1:$AO$5",
            "sel": "4",
            "dropLines": "8",
        },
    )
    add(
        p,
        "list: VML second, properties fourth",
        "List",
        _RANGE + _sel(2) + "<x:SelType>Single</x:SelType>",
        props={"objectType": "List", "dx": "16", "fmlaRange": "$AO$1:$AO$5", "sel": "4"},
    )
    add(
        p,
        "scroll: VML 30, properties 80",
        "Scroll",
        scroll(30),
        props={"objectType": "Scroll", "dx": "16", "max": "100", "page": "10", "val": "80"},
    )
    add(
        p,
        "spin: VML 2, properties 8",
        "Spin",
        "<x:Val>2</x:Val><x:Min>0</x:Min><x:Max>10</x:Max><x:Inc>1</x:Inc>",
        props={"objectType": "Spin", "dx": "16", "max": "10", "val": "8"},
    )
    add(
        p,
        "check: properties checked, link false",
        "Checkbox",
        "<x:Checked>1</x:Checked>",
        link=False,
        props={"objectType": "CheckBox", "checked": "Checked", "lockText": "1"},
    )
    add(
        p,
        "check: anchors apart",
        "Checkbox",
        "<x:Checked>1</x:Checked>",
        moved=(1, 2),
        props={"objectType": "CheckBox", "checked": "Checked", "lockText": "1"},
    )
    add(
        p,
        "check: both checked",
        "Checkbox",
        "<x:Checked>1</x:Checked>",
        props={"objectType": "CheckBox", "checked": "Checked", "lockText": "1"},
    )

    q = "lists"
    saved = (_RANGE + _sel(2) + "<x:SelType>Single</x:SelType>", "<x:LCT>Normal</x:LCT>",
             "<x:Val>0</x:Val><x:Min>0</x:Min><x:Max>5</x:Max><x:Inc>0</x:Inc><x:Page>0</x:Page>"
             "<x:Dx>15</x:Dx>")  # fmt: skip
    listed = {"objectType": "List", "dx": "15", "fmlaRange": "$AO$1:$AO$5", "sel": "2", "val": "0"}
    add(q, "list as the suite writes it", "List", saved[0])
    add(q, "list with LCT", "List", saved[0] + saved[1])
    add(q, "list with values", "List", saved[2] + saved[0])
    add(q, "list as Excel saves it", "List", saved[2] + saved[0] + saved[1])
    add(
        q,
        "list as Excel saves it, with properties",
        "List",
        saved[2] + saved[0] + saved[1],
        props=listed,
        drawn=True,
    )
    add(
        q,
        "list of several as Excel saves it, with properties",
        "List",
        saved[2] + _RANGE + "<x:SelType>Multi</x:SelType><x:MultiSel>1,3</x:MultiSel>" + saved[1],
        props={**listed, "sel": "0", "seltype": "multi", "multiSel": "1,3"},
        drawn=True,
    )
    add(
        q,
        "button between two rectangles",
        "Button",
        _CENTERED,
        size=(2, 0, 3, 0),
        props={"objectType": "Button", "lockText": "1"},
        drawn=True,
        between=True,
    )
    add(q, "check between two rectangles", "Checkbox", "<x:Checked>1</x:Checked>",
        size=(2, 0, 3, 0), props={"objectType": "CheckBox", "checked": "Checked",
                                  "lockText": "1"}, drawn=True, between=True)  # fmt: skip
    add("made", "list box and drop-down Excel made", "List")

    def excel(name: str, window: str = "items", vml_flat: bool = True, flat: bool = True,
              props: bool | dict[str, str] = True, size: Size = (2, 0, 4, 0),
              look: str | None = EXCEL_LOOK,
              autos: bool = False, **values: Any) -> None:  # fmt: skip
        """A list box as Excel wrote the one it added, with ``values`` changed (VML and
        properties alike unless ``props`` is a dictionary of its own)."""
        v = {"val": 0, "max": 1, "page": 4, "sel": 2, "multi": None, "link": None, **values}
        client = (
            "<x:SizeWithCells/>"
            f"<x:Val>{v['val']}</x:Val><x:Min>0</x:Min><x:Max>{v['max']}</x:Max><x:Inc>1</x:Inc>"
            f"<x:Page>{v['page']}</x:Page><x:Dx>15</x:Dx>{_RANGE}{_sel(v['sel'])}"
            + ("<x:NoThreeD2/>" if vml_flat else "")
            + ("<x:SelType>Multi</x:SelType>" if v["multi"] else "<x:SelType>Single</x:SelType>")
            + (f"<x:MultiSel>{v['multi']}</x:MultiSel>" if v["multi"] else "")
            + "<x:LCT>Normal</x:LCT>"
        )
        part = {"objectType": "List", "dx": "15", "fmlaRange": "$AO$1:$AO$5"}
        if flat:
            part["noThreeD"] = "1"
        if v["sel"]:
            part["sel"] = str(v["sel"])
        if v["multi"]:
            part |= {"seltype": "multi", "multiSel": v["multi"]}
        part["val"] = str(v["val"])
        chosen = props if isinstance(props, dict) else part if props else None
        add(window, name, "List", client, size=size, props=chosen, drawn=chosen is not None,
            look=look, autos=autos, link=v["link"])  # fmt: skip

    excel("Excel's form")
    excel("Page 0", page=0)
    excel("Page 2, Max 3", page=2, max=3)
    excel("Max 5", max=5)
    excel("Max 0", max=0)
    excel("flat in the properties only", vml_flat=False)
    excel("flat in the VML only", flat=False)
    excel("not flat", vml_flat=False, flat=False)
    excel("VML only", props=False)
    excel("VML only, Page 0", props=False, page=0)
    excel("VML only, not flat", props=False, vml_flat=False)
    excel("no fill or line", look=None)
    excel("AutoFill and AutoLine off", autos=True)
    excel("no selection", sel=0)
    excel("Val 1", val=1)
    excel("first and third", sel=0, multi="1,3")
    excel("6 rows high", size=(2, 0, 6, 0))
    excel("2 rows high", size=(2, 0, 2, 0))
    s0 = _RANGE + _sel(2) + "<x:SelType>Single</x:SelType>"
    add("items", "suite's form, Page 4", "List", s0 + "<x:Page>4</x:Page>")
    add("items", "suite's form, Max 1 and Page 4", "List",
        "<x:Max>1</x:Max><x:Page>4</x:Page>" + s0)  # fmt: skip
    m = "items_more"
    add(m, "suite's form, flat", "List", s0 + "<x:NoThreeD2/>")
    add(m, "suite's form, Max 1", "List", "<x:Max>1</x:Max>" + s0)
    add(m, "suite's form, Page 4, flat", "List", s0 + "<x:Page>4</x:Page><x:NoThreeD2/>")
    excel("fifth selected", m, sel=5)
    excel("6 rows high, Page 6, Max 0", m, size=(2, 0, 6, 0), page=6, max=0)
    excel("6 rows high, Page 8, Max 0", m, size=(2, 0, 6, 0), page=8, max=0)
    listed = {"objectType": "List", "dx": "15", "fmlaRange": "$AO$1:$AO$5", "noThreeD": "1",
              "sel": "2", "val": "0"}  # fmt: skip
    excel("properties Page 0", m, props={**listed, "page": "0"})
    excel("VML Page 0, properties Page 4 and Max 1", m, page=0,
          props={**listed, "page": "4", "max": "1"})  # fmt: skip
    excel("second, link fourth", m, link=4)
    excel("Val 1, fifth selected", m, val=1, sel=5)
    return found


EXCEL_LOOK = 'fillcolor="white [65]" strokecolor="black [64]"'
"""The fill and line of the list box Excel added (``made``)."""
CASES = tuple(_cases())
MADE = ROOT / "tests" / "files" / "excel_controls.xlsx"
"""The workbook of the window ``made``, as Excel saved it."""

BETWEEN = ("C00000", "2E75B6")
"""The rectangles around a control in the drawing part's order: the one before it, then the one
after; each 3 columns by 3 rows, the first a column and a row up and left of the control, the
second a column and a row down and right."""


def _of(window: str) -> list[Case]:
    return [c for c in CASES if c.window == window]


def _start(k: int) -> tuple[int, int]:
    """The 0-based column and row of the ``k``-th region's control: its second cell."""
    first, _ = region(k)
    letters = first.rstrip("0123456789")
    column = 0
    for ch in letters:
        column = column * 26 + ord(ch) - 64
    return column, int(first[len(letters) :])


def hidden_rows(window: str) -> list[int]:
    """The rows hidden under the controls over a hidden row: the third of each one's span."""
    return [_start(k)[1] + 3 for k, c in enumerate(_of(window)) if "hidden row" in c.name]


def anchor(k: int, case: Case) -> tuple[int, int, int, int, int, int, int, int]:
    """The VML anchor of the ``k``-th case: columns and rows 0-based, offsets in pixels."""
    column, row = _start(k)
    columns, dx, rows, dy = case.size or SIZES[case.kind][0]
    return column, 0, row, 0, column + columns, dx, row + rows, dy


def _link(k: int, case: Case) -> str:
    return f"<x:FmlaLink>${LINKS}${k + 1}</x:FmlaLink>" if case.link is not None else ""


def _vml(window: str) -> str:
    shapes = []
    for k, case in enumerate(_of(window)):
        caption = _TEXT.get(case.kind)
        text = case.text or (
            f'<div style=\'text-align:{"center" if case.kind == "Button" else "left"}\'>'
            f'<font face="Calibri" size="220" color="#000000">{caption}</font></div>'
            if caption else ""
        )  # fmt: skip
        box = (
            f"<v:textbox style='mso-direction-alt:auto' o:singleclick=\"f\">{text}</v:textbox>"
            if text
            else ""
        )
        found = anchor(k, case)
        where = ", ".join(str(n) for n in found)
        # the box in points on the default cells (48 by 15 pt), as the anchor places it
        x0, y0 = found[0] * 48 + found[1] * 0.75, found[2] * 15 + found[3] * 0.75
        x1, y1 = found[4] * 48 + found[5] * 0.75, found[6] * 15 + found[7] * 0.75
        shapes.append(
            f'<v:shape id="_x0000_s{1025 + k}" type="#_x0000_t201" style=\'position:absolute;'
            f"margin-left:{x0:g}pt;margin-top:{y0:g}pt;width:{x1 - x0:g}pt;height:{y1 - y0:g}pt;"
            f"z-index:{k + 1}'"
            + (' filled="f" stroked="f"' if case.look is None else f" {case.look}")
            + ' o:insetmode="auto">'
            + ("" if case.look is None else '<v:fill color2="white [65]"/>')
            + '<o:lock v:ext="edit" rotation="t"/>'
            f'{box}<x:ClientData ObjectType="{case.kind}"><x:Anchor>{where}</x:Anchor>'
            + ("<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>" if case.autos else "")
            + f"{_link(k, case)}{case.client}</x:ClientData></v:shape>"
        )
    return (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:'
        'office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit">'
        '<o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t201" '
        'coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke '
        'joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" '
        'o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>'
        + "".join(shapes)
        + "</xml>"
    )


_NAMES = {"Button": "Button", "Checkbox": "Check Box", "Radio": "Option Button",
          "Drop": "Drop Down", "List": "List Box", "Spin": "Spinner", "Scroll": "Scroll Bar",
          "GBox": "Group Box", "Label": "Label"}  # fmt: skip


def _marker(name: str, column: int, dx: int, row: int, dy: int) -> str:
    return (f"<{name}><xdr:col>{column}</xdr:col><xdr:colOff>{dx * 9525}</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>{dy * 9525}</xdr:rowOff></{name}>")  # fmt: skip


def _controls(window: str) -> str:
    """The sheet's ``<controls>``, as Excel writes it, for the cases with properties."""
    entries = []
    for k, case in enumerate(_of(window)):
        if case.props is None:
            continue
        c0, dx0, r0, dy0, c1, dx1, r1, dy1 = anchor(k, case)
        mc, mr = case.moved
        entries.append(
            f'<mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="{1025 + k}" '
            f'r:id="rIdCtrl{k + 1}" name="{_NAMES[case.kind]} {k + 1}"><controlPr '
            'defaultSize="0" '
            + ('autoFill="0" autoLine="0" ' if case.autos else "")
            + 'autoPict="0"><anchor moveWithCells="1">'
            f"{_marker('from', c0 + mc, dx0, r0 + mr, dy0)}"
            f"{_marker('to', c1 + mc, dx1, r1 + mr, dy1)}</anchor></controlPr></control>"
            "</mc:Choice></mc:AlternateContent>"
        )
    if not entries:
        return ""
    return (
        f'<mc:AlternateContent xmlns:mc="{_MC}"><mc:Choice Requires="x14" xmlns:x14="{_X14}" '
        f'xmlns:xdr="{_XDR}"><controls>{"".join(entries)}</controls></mc:Choice>'
        "</mc:AlternateContent>"
    )


def _props(case: Case) -> str:
    attributes = " ".join(f'{k}="{v}"' for k, v in (case.props or {}).items())
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<formControlPr xmlns="{_X14}" {attributes}/>'
    )


def fill(window: str) -> Callable[[Any], list[str]]:
    def write(ws: Any) -> list[str]:
        for k, case in enumerate(_of(window)):
            if case.link is not None:
                ws[f"{LINKS}{k + 1}"] = case.link
        for n, item in enumerate(ITEMS, 1):
            ws[f"{'D' if window == 'made' else 'AO'}{n}"] = item  # Excel's controls list D1:D5
        for row in hidden_rows(window):
            ws.row_dimensions[row].hidden = True
        return measured(window)

    return write


def measured(window: str) -> list[str]:
    return ["A1", *dict.fromkeys(c for k in range(len(_of(window))) for c in region(k))]


def postprocess(window: str) -> Callable[[Path], None]:
    def edit(path: Path) -> None:
        if window == "made":
            _transplant(path)
            return
        if any(c.drawn for c in _of(window)):
            _add_drawing(path, window)
        add_controls(path, window)

    return edit


def _transplant(path: Path) -> None:
    """Excel's saved controls (``MADE``) moved into a saved workbook, part for part as Excel
    wrote them: the VML, the drawing part, the properties parts, and the sheet's ``<drawing>``,
    ``<legacyDrawing>`` and ``<controls>`` with their relationships; the workbook's own cells
    (the items, the capture's markers) kept."""
    with zipfile.ZipFile(MADE) as made:
        parts = {n: made.read(n) for n in made.namelist()
                 if n.startswith(("xl/drawings/", "xl/ctrlProps/"))}  # fmt: skip
        rels = made.read("xl/worksheets/_rels/sheet1.xml.rels")
        sheet = made.read("xl/worksheets/sheet1.xml").decode("utf-8")
        types = made.read("[Content_Types].xml").decode("utf-8")
    tail = sheet[sheet.index("<drawing ") : sheet.rindex("</worksheet>")]
    added = "".join(re.findall(r"<(?:Default Extension=\"vml\"|Override PartName=\"/xl/"
                               r"(?:drawings|ctrlProps)/)[^>]*/>", types))  # fmt: skip
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    if any(info.filename in parts for info, _ in items):
        raise ValueError("the workbook has drawings already")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                for prefix, uri in (("r", _R), ("xdr", _XDR), ("x14", _X14)):
                    if f'xmlns:{prefix}="' not in text.split(">", 2)[0] + text.split(">", 2)[1]:
                        text = text.replace("<worksheet ", f'<worksheet xmlns:{prefix}="{uri}" ', 1)
                at = text.rindex("</worksheet>")
                data = (text[:at] + tail + text[at:]).encode("utf-8")
            elif info.filename == "[Content_Types].xml":
                data = data.decode("utf-8").replace("</Types>", added + "</Types>").encode()
            archive.writestr(info, data)
        archive.writestr("xl/worksheets/_rels/sheet1.xml.rels", rels)
        for name, data in parts.items():
            archive.writestr(name, data)


def _drawn_entry(k: int, case: Case) -> str:
    """A control's entry in the drawing part, as Excel saves one: a hidden rectangle linked to the
    VML shape (``a14:compatExt``) at the control's anchor."""
    c0, dx0, r0, dy0, c1, dx1, r1, dy1 = anchor(k, case)
    return (
        f'<mc:AlternateContent xmlns:mc="{_MC}"><mc:Choice xmlns:a14="http://schemas.microsoft'
        '.com/office/drawing/2010/main" Requires="a14"><xdr:twoCellAnchor>'
        f"{_marker('xdr:from', c0, dx0, r0, dy0)}{_marker('xdr:to', c1, dx1, r1, dy1)}"
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{1025 + k}" '
        f'name="{_NAMES[case.kind]} {k + 1}" hidden="1"><a:extLst><a:ext uri="{{63B3BB69-23CF-'
        f'44E3-9099-C40C66FF867C}}"><a14:compatExt spid="_x0000_s{1025 + k}"/></a:ext>'
        '</a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode="auto"><a:xfrm>'
        '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
        "</a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr></xdr:sp><xdr:clientData/>"
        "</xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>"
    )


def _add_drawing(path: Path, window: str) -> None:
    """The drawing part: each drawn control's entry, in case order, a control between two
    rectangles (``BETWEEN``) after the first and before the second. A window without
    rectangles gets its part from one written and then taken out."""
    from capture.drawing import Shape, add_pictures

    shapes = []
    for k, case in enumerate(_of(window)):
        if case.between:
            c0, _, r0, *_ = anchor(k, case)
            for n, (dc, dr) in enumerate(((-1, -1), (1, 1))):
                start = (c0 + dc, 0, r0 + dr, 0)
                shapes.append(Shape("twoCell", start, (c0 + dc + 3, 0, r0 + dr + 3, 0),
                                    fill=BETWEEN[n], name=f"{case.name} {n}"))  # fmt: skip
    spare = not shapes
    if spare:
        shapes.append(Shape("twoCell", (0, 0, 0, 0), (1, 0, 1, 0), fill="FFFFFF", name="spare"))
    add_pictures(path, shapes)
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/drawings/drawing1.xml":
                data = _interleaved(data.decode("utf-8"), window, spare).encode("utf-8")
            archive.writestr(info, data)


def _interleaved(text: str, window: str, spare: bool = False) -> str:
    """The drawing part's rectangles, with each drawn control's entry in its place (the one
    rectangle left out where it is ``spare``)."""
    start = text.index("<xdr:twoCellAnchor")
    end = text.rindex("</xdr:twoCellAnchor>") + len("</xdr:twoCellAnchor>")
    rectangles = re.findall(r"<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>", text[start:end], re.S)
    placed: list[str] = []
    for k, case in enumerate(_of(window)):
        if case.between:
            placed += [rectangles.pop(0), _drawn_entry(k, case), rectangles.pop(0)]
        elif case.drawn:
            placed.append(_drawn_entry(k, case))
    if spare:
        rectangles.pop()
    if rectangles:
        raise ValueError(f"{window}: {len(rectangles)} rectangles left over")
    return text[:start] + "".join(placed) + text[end:]


def add_controls(path: Path, window: str) -> None:
    """The window's controls added to the first sheet of a saved workbook."""
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    names = {info.filename for info, _ in items}
    sheet_part = "xl/worksheets/sheet1.xml"
    sheet_rels = "xl/worksheets/_rels/sheet1.xml.rels"
    vml = "xl/drawings/vmlDrawing1.vml"
    if vml in names:
        raise ValueError(f"{vml} exists already")
    with_props = [(k, c) for k, c in enumerate(_of(window)) if c.props is not None]
    rels = f'<Relationship Id="rIdVml1" Type="{_REL_VML}" Target="../drawings/vmlDrawing1.vml"/>'
    rels += "".join(
        f'<Relationship Id="rIdCtrl{k + 1}" Type="{_REL_CTRL}" '
        f'Target="../ctrlProps/ctrlProp{k + 1}.xml"/>'
        for k, _ in with_props
    )
    types = "".join(
        f'<Override PartName="/xl/ctrlProps/ctrlProp{k + 1}.xml" '
        'ContentType="application/vnd.ms-excel.controlproperties+xml"/>'
        for k, _ in with_props
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == sheet_part:
                text = xmlform.standard_form(data.decode("utf-8"))
                if 'xmlns:r="' not in text.split(">", 2)[1] + text.split(">", 2)[0]:
                    text = text.replace("<worksheet ", f'<worksheet xmlns:r="{_R}" ', 1)
                later = "legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|"
                found = re.search(rf"<({later}tableParts|extLst)\b", text)
                at = found.start() if found else text.rindex("</worksheet>")
                text = text[:at] + '<legacyDrawing r:id="rIdVml1"/>' + _controls(window) + text[at:]
                data = text.encode()
            elif info.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                if 'Extension="vml"' not in text:
                    types += (
                        '<Default Extension="vml" '
                        'ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
                    )
                data = text.replace("</Types>", types + "</Types>").encode()
            elif info.filename == sheet_rels:
                data = data.decode().replace("</Relationships>", rels + "</Relationships>").encode()
            archive.writestr(info, data)
        if sheet_rels not in names:
            archive.writestr(
                sheet_rels,
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns='
                f'"http://schemas.openxmlformats.org/package/2006/relationships">{rels}'
                "</Relationships>",
            )
        archive.writestr(vml, _vml(window))
        for k, case in with_props:
            archive.writestr(f"xl/ctrlProps/ctrlProp{k + 1}.xml", _props(case))


def build(folder: Path) -> list[Path]:
    """The workbooks ``controls_<window>.xlsx`` in ``folder``."""
    paths = []
    for window in WINDOWS:
        wb = openpyxl.Workbook()
        fill(window)(wb.active)
        path = folder / f"controls_{window}.xlsx"
        wb.save(path)
        postprocess(window)(path)
        paths.append(path)
    return paths


def _runs(colors: list[str]) -> str:
    out: list[str] = []
    for color in colors:
        if out and out[-1].split("*")[0] == color:
            head, _, count = out[-1].partition("*")
            out[-1] = f"{head}*{int(count or 1) + 1}"
        else:
            out.append(color)
    return ",".join(out)


def measure(cap: Any, window: str) -> list[dict[str, str]]:
    """Every case's region, a record a row of device pixels, from its top-left gridlines."""
    from capture.picture_place import _gridline

    origin = cap.geometry["A1"]
    records = []
    for k, case in enumerate(_of(window)):
        first, last = region(k)
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        start = (
            f"{round(cell['left'] - origin['left'], 3):g},{round(cell['top'] - origin['top'], 3):g}"
        )
        for y in range(top, bottom + 1):
            colors = ["".join(f"{c:02X}" for c in cap.image.pixel(x, y)[:3])
                      for x in range(left, right + 1)]  # fmt: skip
            records.append({
                "window": window, "case": case.name, "region": f"{first}:{last}",
                "start": start, "row": str(y - top), "colors": _runs(colors),
            })  # fmt: skip
    return records


def run() -> None:
    """Capture each window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    for window in WINDOWS:
        capture(fill(window), cells=measured(window), out=BUILD_DIR / window,
                markers=MARKERS, zooms=ZOOMS, name=f"controls_{window}",
                postprocess=postprocess(window))  # fmt: skip
    write()


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``controls.tsv.gz``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR / WINDOWS[0])
    records = [r for w in WINDOWS for cap in load(BUILD_DIR / w) for r in measure(cap, w)]
    lines = [f"# {key}: {value}\n" for key, value in first.items()
             if key not in ("markers", "suite", "workbooks_open_after")]  # fmt: skip
    lines.append("# suite: controls\n" + "\t".join(COLUMNS) + "\n")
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
