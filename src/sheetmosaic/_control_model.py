"""Form controls: the read model's type (``Sheet.controls``) and the layout's (§4.25)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Literal

if TYPE_CHECKING:
    import xlio

    from sheetmosaic._rendered import TextRun
    from sheetmosaic._shape_model import LineDraw, Paint, PathCommand

ControlKind = Literal[
    "button",
    "check_box",
    "option_button",
    "drop_down",
    "list_box",
    "spinner",
    "scroll_bar",
    "group_box",
    "label",
]
"""A form control's kind."""

CheckState = Literal["checked", "unchecked", "mixed"]
"""A check box's or option button's state."""


@dataclass(frozen=True, slots=True)
class Control:
    """A form control on the sheet, with the state Excel shows as the sheet opens (§4.25).

    Excel keeps a control twice: as a VML shape and, from Excel 2010, as a properties part with
    an entry in the sheet's ``<controls>``. Where both are present the properties part and the
    entry's anchor win; a control of VML only takes its linked cell's value over its stored
    state (captured on both platforms, ``controls``).

    Attributes:
        kind: What it is.
        name: Its name (``Check Box 3``), or ``None``.
        text: Its caption, or ``None`` for none (a drop-down, list box, spinner or scroll bar).
        anchor: Where it is anchored, as ``Picture.anchor``: the ``<controls>`` entry's anchor,
            else ``x:Anchor``'s cells and pixels as the two-cell anchor they are, a pixel 1 pt
            on the Mac and 0.75 on Windows (captured, ``note_boxes``); ``None`` when neither
            is given.
        checked: A check box's or option button's state, else ``None``.
        selected: The selected items, 1-based (a list box of several can hold more than one).
        items: A drop-down's or list box's items, the text of the cells of its range.
        value: A spinner's or scroll bar's value, else ``None``.
        minimum: Its minimum.
        maximum: Its maximum.
        linked_cell: The cell its value is linked to, as written (``$A$1``), or ``None``.
        hidden: It is hidden.
    """

    kind: ControlKind
    name: str | None = None
    text: str | None = None
    anchor: xlio.Anchor | None = None
    checked: CheckState | None = None
    selected: tuple[int, ...] = ()
    items: tuple[str, ...] = ()
    value: int | None = None
    minimum: int | None = None
    maximum: int | None = None
    linked_cell: str | None = None
    hidden: bool = False
    _flat: bool = field(default=False, repr=False, compare=False)
    """Drawn without its 3-D look (``NoThreeD``)."""
    _horizontal: bool = field(default=False, repr=False, compare=False)
    """A scroll bar across (``Horiz``)."""
    _runs: tuple[tuple[str, str | None, float | None, str | None, bool, bool], ...] = field(
        default=(), repr=False, compare=False
    )
    """The caption's runs: text, face, size in points, ``RRGGBB``, bold, italic."""
    _page: int | None = field(default=None, repr=False, compare=False)
    """A list box's lines shown, its VML ``Page`` (which its properties part's ``page`` does not
    change); ``None`` where it has none. A list of none draws no items."""
    _top: int = field(default=0, repr=False, compare=False)
    """A list box's first line shown: the count of items scrolled past (``val``)."""
    _dx: int | None = field(default=None, repr=False, compare=False)
    """Its properties part's ``dx``: a list box's scroll track, in control pixels, less one."""
    _order: int | None = field(default=None, repr=False, compare=False)
    """Its place in the drawing part's order, where it has an entry there; else ``None``."""


@dataclass(frozen=True, slots=True)
class ControlPart:
    """One piece of a control as drawn: a path filled and stroked, in the control's frame.

    Attributes:
        path: The outline, in points from the control's top-left corner.
        fill: What fills it, or ``None``.
        line: Its stroke, or ``None``.
    """

    path: tuple[PathCommand, ...]
    fill: Paint | None = None
    line: LineDraw | None = None


@dataclass(frozen=True, slots=True)
class ControlDraw:
    """A form control placed and resolved for an output to draw (§4.25).

    In points from the rendered range's top-left corner, as Excel draws it on the sheet's
    platform (captured, ``controls`` and ``windows/controls``).

    Attributes:
        control: The control.
        left: Its box's left edge.
        top: Its box's top edge.
        width: Its box's width.
        height: Its box's height.
        parts: What it draws, back to front: faces, frames, marks and arrows.
        text: Its caption, or a drop-down's chosen item, as runs in sheet points, each clipped
            to the control's box.
    """

    control: Control
    left: float
    top: float
    width: float
    height: float
    parts: tuple[ControlPart, ...] = ()
    text: tuple[TextRun, ...] = ()
