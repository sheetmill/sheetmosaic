"""A sheet's notes and threaded comments from xlio (§4.23), each note joined to its box."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

import xlio

from sheetmosaic._comment_model import Comment, ThreadedComment
from sheetmosaic._runs_model import TextSpan


def read_comments(
    source: xlio.Sheet, spans: Callable[[Any], tuple[TextSpan, ...]]
) -> tuple[tuple[Comment, ...], tuple[ThreadedComment, ...]]:
    """The sheet's notes, each with its VML box, and its threaded comments, in file order.

    ``spans`` turns a note's ``xlio.RichString`` into runs in their fonts. A box is the VML
    shape of object type ``Note`` whose ``x:Row`` and ``x:Column`` are the note's cell; the first
    such shape when the file has several.
    """
    notes = source.comments
    threads = source.threaded_comments
    if not notes and not threads:
        return (), ()
    boxes: dict[tuple[int, int], Any] = {}
    vml = source.legacy_drawing if notes else None
    for shape in vml.shapes if vml is not None else ():
        if shape.object_type == "Note" and shape.row is not None and shape.column is not None:
            boxes.setdefault((shape.row, shape.column), shape)
    comments = []
    for note in notes:
        at = _position(note.ref)
        box = boxes.get(at) if at is not None else None
        comments.append(
            Comment(
                ref=note.ref,
                author=note.author,
                author_id=note.author_id,
                text=spans(note.text),
                uid=note.uid,
                anchor=tuple(box.anchor) if box is not None and box.anchor else None,
                visible=box.visible if box is not None else False,
                style=box.style if box is not None else None,
                attributes=dict(box.attributes) if box is not None else {},
                fill=dict(box.fill) if box is not None and box.fill is not None else None,
                stroke=dict(box.stroke) if box is not None and box.stroke is not None else None,
                shadow=dict(box.shadow) if box is not None and box.shadow is not None else None,
            )
        )
    found = tuple(
        ThreadedComment(t.ref, t.id, t.parent_id, t.person_id, t.person, t.date, t.done, t.text)
        for t in threads
    )
    return tuple(comments), found


def _position(ref: str) -> tuple[int, int] | None:
    """A cell reference's 0-based row and column, or ``None`` for one that is not a cell."""
    letters = ref.rstrip("0123456789").lstrip("$").upper()
    digits = ref[len(ref.rstrip("0123456789")) :]
    if not letters.isalpha() or not digits or len(letters) > 3:
        return None
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    return int(digits) - 1, column - 1
