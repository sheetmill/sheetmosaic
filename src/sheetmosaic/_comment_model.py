"""Notes and threaded comments: the read model's types (``Sheet.comments``, §4.23).

Their fields take xlio's names: a :class:`Comment` joins xlio's ``Comment`` and its box's
``VmlShape``, as :class:`~sheetmosaic.Picture` joins xlio's drawing object and picture.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Literal

import xlio

if TYPE_CHECKING:
    from sheetmosaic._runs_model import TextSpan


@dataclass(frozen=True, slots=True)
class Comment:
    """A note on a cell: what Excel calls a note (the comments part), with its box.

    A threaded comment's placeholder note (author ``tc={id}``, ``uid`` the thread's id) is one
    too, as the file holds it; Excel shows the thread instead (:class:`ThreadedComment`). The
    box's fields are its VML shape's (``xlio.VmlShape``), joined by the shape's row and column;
    a note without a shape has them empty.

    Attributes:
        ref: The cell, as ``C3``.
        author: The author's name, or ``None`` when ``author_id`` leads nowhere.
        author_id: The index into the part's authors, or ``None``.
        text: The text in runs, each in its resolved font.
        uid: ``xr:uid``, which a thread's placeholder note shares with the thread, or ``None``.
        anchor: ``x:Anchor``'s eight numbers (left column, its offset in pixels, top row, its
            offset, right column, offset, bottom row, offset, all 0-based), or ``None``.
        visible: ``x:Visible``: the box is shown, not only on hover.
        style: The shape's ``style`` as written (its place and size without an anchor), or
            ``None``.
        attributes: The shape's attributes as written (``fillcolor``, ``strokecolor``, ...).
        fill: ``v:fill``'s attributes, or ``None``.
        stroke: ``v:stroke``'s attributes, or ``None``.
        shadow: ``v:shadow``'s attributes, or ``None``.
    """

    ref: str
    author: str | None = None
    author_id: int | None = None
    text: tuple[TextSpan, ...] = ()
    uid: str | None = None
    anchor: tuple[int, ...] | None = None
    visible: bool = False
    style: str | None = None
    attributes: Mapping[str, str] = field(default_factory=dict)
    fill: Mapping[str, str] | None = None
    stroke: Mapping[str, str] | None = None
    shadow: Mapping[str, str] | None = None


@dataclass(frozen=True, slots=True)
class ThreadedComment:
    """One comment of a thread on a cell (the threaded comments part), in file order.

    Attributes:
        ref: The cell, as ``C3``.
        id: Its id, or ``None``.
        parent_id: The thread's first comment's id, for a reply; ``None`` for the first.
        person_id: Its author's id, or ``None``.
        person: Its author (``xlio.Person``: ``id``, ``display_name``, ``user_id``,
            ``provider_id``), or ``None`` when the id leads nowhere.
        date: The time written (``dT``), as written, or ``None``.
        done: The thread is resolved (on its first comment).
        text: The text.
    """

    ref: str
    id: str | None = None
    parent_id: str | None = None
    person_id: str | None = None
    person: xlio.Person | None = None
    date: str | None = None
    done: bool = False
    text: str = ""


NotesOption = Literal["off", "shown", "hover", "all"]
"""Which notes ``Sheet.layout`` lays out (its ``notes``)."""
NOTES_OPTIONS: tuple[NotesOption, ...] = ("off", "shown", "hover", "all")

NoteMark = Literal["note", "thread", "resolved"]
"""A cell's mark: a note's triangle, an open thread's, a resolved thread's."""


@dataclass(frozen=True, slots=True)
class NoteDraw:
    """A note or a thread laid out for an output to draw (§4.23).

    Made under ``notes`` other than ``"off"``; places in points from the rendered range's
    top-left corner, resolved for the sheet's platform as Excel draws them (captures
    ``note_marks``, ``note_boxes`` and their Windows twins).

    Attributes:
        row: The cell's row.
        column: The cell's column.
        comment: The note, or ``None`` for a thread.
        thread: A thread's comments, its first then the replies in file order; empty for a note.
        mark: The cell's mark.
        mark_left: The mark's left edge: it is a right triangle (a note) or a flag (a thread)
            in the cell's top-right corner, its right edge on the cell's.
        mark_top: Its top, a device pixel under the cell's top gridline.
        mark_size: Its width and height (6 pt on the Mac and 4.5 on Windows for a note, 8 and 6
            for a thread).
        mark_color: Its color, ``RRGGBB``: a note's red, an open thread's purple (the Mac's and
            Windows' differ), a resolved one's gray.
        box: A note's box, left, top, width and height, where the option draws it; else ``None``.
        shown: The box is drawn as the sheet opens; under ``"hover"`` the others show on hover.
        line: From the cell's top-right corner to the box's top-left, when there is a box.
        fill: The box's fill, ``RRGGBB``.
        stroke: The box's line color, ``RRGGBB``.
        stroke_width: The box's line width in points.
        shadow: The box casts Excel's shadow, right and below.
    """

    row: int
    column: int
    comment: Comment | None
    thread: tuple[ThreadedComment, ...]
    mark: NoteMark
    mark_left: float
    mark_top: float
    mark_size: float
    mark_color: str = "FF0000"
    box: tuple[float, float, float, float] | None = None
    shown: bool = False
    line: tuple[float, float, float, float] | None = None
    fill: str = "FFFFE1"
    stroke: str = "000000"
    stroke_width: float = 0.75
    shadow: bool = False
