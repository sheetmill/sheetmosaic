"""Place the sheet's pictures on the page (§4.22): ``RenderedSheet.pictures``.

Only the ``excel`` mode places them, in points. A two-cell picture's corners lie on the cell grid
plus their offsets, an offset clamped to its cell (so one into a hidden row or column, of no size,
is dropped), and a box of no width or height is not drawn; a one-cell picture lies at its corner
at its own size; an absolute one at its position from the sheet's corner. A hidden picture is not
drawn. As captured on both platforms (``picture_place``).
"""

from __future__ import annotations

import math
from collections.abc import Callable
from dataclasses import dataclass
from typing import TYPE_CHECKING, Literal, TypeAlias

import xlformat
import xlio

from sheetmosaic._control_draw import PIXEL as CONTROL_PIXEL
from sheetmosaic._control_draw import resolve as resolve_control
from sheetmosaic._control_model import Control, ControlDraw
from sheetmosaic._model import Row
from sheetmosaic._page import MAX_COLUMN, MAX_ROW
from sheetmosaic._picture_model import Picture, PictureDraw
from sheetmosaic._read_pictures import Loader
from sheetmosaic._rows import row_height
from sheetmosaic._shape_draw import codes as shape_codes
from sheetmosaic._shape_draw import resolve
from sheetmosaic._shape_model import GroupLevel, Shape, ShapeDraw

if TYPE_CHECKING:
    from sheetmosaic._layout import Draft
    from sheetmosaic._model import Sheet
    from sheetmosaic._rendered import RenderedSheet

EMU = 12_700

DRAWN_TYPES = frozenset({"image/png", "image/jpeg", "image/jpg", "image/gif", "image/bmp"})
"""The content types a browser draws (with SVG, which a picture's ``svgBlip`` holds)."""

Kind: TypeAlias = Literal["image", "linked", "format", "unread"]


def kind(picture: Picture) -> Kind:
    """What an output can draw of a picture, told without reading its image.

    ``image``: its image (or SVG version); ``linked``: a linked picture, never fetched;
    ``format``: an image a browser does not draw (EMF, WMF, TIFF); ``unread``: its image part is
    missing, or the book is closed.
    """
    image, loader = picture.image, picture._load
    svg = image.svg is not None if image is not None else isinstance(loader, Loader) and loader.svg
    if image is None and picture.content_type is None and not svg:
        return "linked" if picture.link_target is not None else "unread"
    if not svg and (picture.content_type or "").lower() not in DRAWN_TYPES:
        return "format"
    if image is None and (loader is None or (isinstance(loader, Loader) and loader.closed())):
        return "unread"
    return "image"


def transformed(picture: Picture) -> bool:
    """Whether the picture is cropped, rotated or flipped."""
    crop = picture.crop is not None and any(picture.crop)
    return crop or picture.rotation % 360 != 0 or picture.flip_h or picture.flip_v


def presence(rendered: RenderedSheet) -> dict[str, int]:
    """The census's picture, shape and control codes and their counts.

    In ``excel`` mode the pictures placed, and how each can be drawn; in the others, which place
    none, only the count of the pictures the sheet draws.
    """
    if rendered.mode != "excel":
        sheet = rendered.sheet
        return {
            "picture": sum(1 for p in sheet.pictures if not p.hidden and not p._group_hidden),
            "shape": sum(
                1 for s in sheet.shapes if s._drawn and not s.hidden and not s._group_hidden
            ),
            "control": sum(1 for c in sheet.controls if not c.hidden),
        }
    pictures = [draw.picture for draw in rendered.pictures]
    counts = {
        "picture": len(pictures),
        "picture.transform": 0,
        "picture.line": 0,
        "shape": len(rendered.shapes),
        "control": len(rendered.controls),
        "shape.gradient": 0,
        "shape.pattern": 0,
        "shape.effect": 0,
    }
    for draw in rendered.shapes:
        for code in shape_codes(draw.shape):
            counts[code] += 1
    for picture in pictures:
        found = kind(picture)
        if found != "image":
            code = f"picture.{found}"
            counts[code] = counts.get(code, 0) + 1
            continue
        counts["picture.transform"] += transformed(picture)
        counts["picture.line"] += picture._lined
    return counts


def pictures_pass(draft: Draft) -> None:
    """Each picture and shape of the sheet the rendered range shows, placed, in z-order.

    The file's order, across pictures and shapes and across anchor kinds, as Excel draws it on
    Windows (captured, ``windows/drawing_layers``). A group's member is placed in its group's
    box, as the groups it lies in turn and flip it (``_member``); a shape not drawn so far
    (``Shape._drawn``) is reported by the reader and not placed. The layout has added columns
    and rows past the used range as far as the objects reach (``reach``, ``range_edge``). Where
    it did not (a given range cutting through the data, or too many cells), a corner past the
    range lies on the columns and rows beyond it at their default sizes, and the object is drawn
    as far as the range's edge and reported.
    """
    sheet = draft.sheet
    listed: list[Picture | Shape | Control] = [
        *sheet.pictures,
        *(s for s in sheet.shapes if s._drawn),
        *sheet.controls,
    ]
    # A control with an entry in the drawing part takes its place there (captured on both
    # platforms, controls). One of VML only goes after every drawing object
    # (unverified: no capture in this repository yet).
    objects = sorted(listed, key=lambda o: math.inf if o._order is None else o._order)
    if draft.mode != "excel" or not objects:
        return
    if not draft.rows or not draft.columns:  # nothing laid out: every shown object is outside
        for item in objects:
            if not item.hidden and not getattr(item, "_group_hidden", False):
                kind = _kind(item)
                if kind == "control":
                    continue  # no code of its own yet: left out with the range
                draft.notes.add(
                    f"{kind}.outside", "omitted", "not_implemented", detail=item.name or ""
                )
        return
    columns = _Axis([(c.index, c.x_pt or 0.0, 0.0 if c.hidden else c.width_pt or 0.0)
                     for c in draft.columns], _default_width(draft))  # fmt: skip
    rows = _Axis([(r.index, r.y_pt or 0.0, r.height_pt or 0.0) for r in draft.rows],
                 row_height(Row(1), sheet))  # an unlisted row  # fmt: skip
    corner = (draft.columns[0].index, draft.rows[0].index)
    placed: list[PictureDraw | ShapeDraw | ControlDraw] = []
    platform = sheet.platform.name
    for item in objects:
        if item.hidden or getattr(item, "_group_hidden", False):
            continue
        kind = _kind(item)
        if isinstance(item, Control):
            box = _control_box(item.anchor, columns, rows, corner == (1, 1), platform)
        else:
            box = _box(item.anchor, columns, rows, corner == (1, 1))
        if box is not None:
            if box[2] <= 0 or box[3] <= 0:
                continue  # Excel draws nothing
            left, top, width, height = box
            right, bottom = left + width, top + height
            if left >= columns.end or top >= rows.end or right <= 0 or bottom <= 0:
                box = None  # wholly past the range
            elif kind == "control":
                pass  # drawn as far as the range's edge, with no code of its own yet
            elif left < 0 or top < 0 or right > columns.end or bottom > rows.end:
                draft.notes.add(
                    f"{kind}.cut", "approximated", "not_implemented", detail=item.name or ""
                )
        if box is None and kind == "control":
            continue
        if box is None:
            draft.notes.add(f"{kind}.outside", "omitted", "not_implemented", detail=item.name or "")
            continue
        if isinstance(item, Control):
            parts, text = resolve_control(item, *box, platform)
            placed.append(ControlDraw(item, *box, parts, text))
            continue
        place = _member(box, item._groups, item.rotation, item.flip_h, item.flip_v)
        if isinstance(item, Picture):
            placed.append(PictureDraw(item, *place))
        else:
            swapped = _swapped(place[4])
            w, h = (place[3], place[2]) if swapped else (place[2], place[3])
            found = resolve(item, w, h, sheet.platform.name)
            placed.append(ShapeDraw(item, *place, found.path, found.fill, found.line,
                                    found.shadow, found.glow, found.inner_shadow,
                                    found.reflection))  # fmt: skip
    draft.extra["pictures"] = tuple(d for d in placed if isinstance(d, PictureDraw))
    draft.extra["shapes"] = tuple(d for d in placed if isinstance(d, ShapeDraw))
    draft.extra["controls"] = tuple(d for d in placed if isinstance(d, ControlDraw))
    draft.extra["objects"] = tuple(placed)


Orientation: TypeAlias = tuple[float, bool, bool]
"""Clockwise degrees and the two flips: flipped first, then turned, about the frame's center."""


def _swapped(rotation: float) -> bool:
    """Whether a frame turned this far is its box with width and height swapped (``frame``)."""
    rotation %= 360
    return 45 <= rotation < 135 or 225 <= rotation < 315


def _compose(outer: Orientation, inner: Orientation) -> Orientation:
    """An object turned and flipped by ``inner`` inside a frame turned and flipped by ``outer``.

    A single flip mirrors a turn inside it, so the inner turn counts against the outer one.
    """
    rotation, flip_h, flip_v = outer
    sign = -1.0 if flip_h != flip_v else 1.0
    return (rotation + sign * inner[0]) % 360, flip_h != inner[1], flip_v != inner[2]


def _member(
    box: tuple[float, float, float, float],
    groups: tuple[GroupLevel, ...],
    rotation: float,
    flip_h: bool,
    flip_v: bool,
) -> tuple[float, float, float, float, float, bool, bool]:
    """Where an object is drawn: its box, rotation and flips, as ``PictureDraw`` gives them.

    An object outside groups is drawn in its anchor's box. A group's member lies at its frame's
    fractions of its group's frame (the anchor's box, swapped as a turned picture's is, for the
    outermost group; the member's own frame for a group inside it), and its center is flipped and
    turned about the group's center as the group is; its turn and flips compose with the
    group's. As captured on Windows (``windows/drawing_layers``: a group turned 90 degrees fills
    its anchor's box, a flip mirrors the members' places). The box returned is the one whose
    frame (``frame``) is the member's.
    """
    left, top, width, height = box
    own: Orientation = (rotation % 360, flip_h, flip_v)
    if not groups:
        return left, top, width, height, *own
    cx, cy = left + width / 2, top + height / 2
    outer: Orientation = (groups[0][1] % 360, groups[0][2], groups[0][3])
    w, h = (height, width) if _swapped(outer[0]) else (width, height)
    for k, (fraction, *_) in enumerate(groups):
        fx, fy, fw, fh = fraction
        # the child's center in the group's frame, unturned, from the frame's center
        dx, dy = (fx + fw / 2 - 0.5) * w, (fy + fh / 2 - 0.5) * h
        if outer[1]:
            dx = -dx
        if outer[2]:
            dy = -dy
        turn = math.radians(outer[0])
        cx, cy = (
            cx + dx * math.cos(turn) - dy * math.sin(turn),
            cy + dx * math.sin(turn) + dy * math.cos(turn),
        )
        w, h = fw * w, fh * h
        inner = groups[k + 1] if k + 1 < len(groups) else None
        outer = _compose(outer, (inner[1], inner[2], inner[3]) if inner else own)
    if _swapped(outer[0]):
        w, h = h, w
    return cx - w / 2, cy - h / 2, w, h, *outer


def _default_width(draft: Draft) -> float:
    """A column's default width in points, as the columns added past the range take it."""
    sheet = draft.sheet
    return float(
        xlformat.file_column_metrics(
            None,
            base_col_width=sheet.base_column_width,
            default_col_width=sheet.default_column_width,
            normal_font=draft.fonts.get(sheet.normal_font),
            platform=sheet.platform,
        ).points
    )


class _Axis:
    """The range's columns or rows: each index's start and size in points.

    An index the range skips (a hidden row) starts where the next one shown does, with no size;
    one before or past the range lies on indices of the default size.
    """

    def __init__(self, found: list[tuple[int, float, float]], default: float) -> None:
        self.at: dict[int, tuple[float, float]] = {}
        found.sort()
        for (index, start, size), after in zip(found, [*found[1:], None], strict=True):
            self.at[index] = (start, size)
            if after is not None:
                for skipped in range(index + 1, after[0]):
                    self.at[skipped] = (after[1], 0.0)
        self.first = found[0][0]
        self.last = found[-1][0]
        self.end = found[-1][1] + found[-1][2]
        """Where the range ends, in points from its start."""
        self.default = default

    def get(self, index: int) -> tuple[float, float]:
        found = self.at.get(index)
        if found is not None:
            return found
        if index < self.first:
            return (index - self.first) * self.default, self.default
        return self.end + (index - self.last - 1) * self.default, self.default


def _at(marker: xlio.Marker, columns: _Axis, rows: _Axis) -> tuple[float, float]:
    """A marker's point: its cell's corner plus its offsets, each clamped to its cell."""
    column, row = columns.get(marker.column + 1), rows.get(marker.row + 1)
    x = column[0] + min(max(marker.column_offset / EMU, 0.0), column[1])
    y = row[0] + min(max(marker.row_offset / EMU, 0.0), row[1])
    return x, y


def _kind(item: Picture | Shape | Control) -> str:
    return (
        "picture"
        if isinstance(item, Picture)
        else "shape"
        if isinstance(item, Shape)
        else ("control")
    )


def _control_box(
    anchor: xlio.Anchor | tuple[int, ...] | None,
    columns: _Axis,
    rows: _Axis,
    from_a1: bool,
    platform: str,
) -> tuple[float, float, float, float] | None:
    """A control's box: its entry's anchor as a picture's, else its VML anchor as a note box's.

    A VML anchor's pixel is 1 pt on the Mac and 0.75 on Windows, on the cells; a hidden row
    shrinks the box.
    """
    if anchor is None:
        return None
    if not isinstance(anchor, tuple):
        return _box(anchor, columns, rows, from_a1)
    if len(anchor) != 8:
        return None
    pixel = CONTROL_PIXEL.get(platform, 0.75)
    c0, dx0, r0, dy0, c1, dx1, r1, dy1 = anchor
    x0 = columns.get(c0 + 1)[0] + max(dx0, 0) * pixel
    y0 = rows.get(r0 + 1)[0] + max(dy0, 0) * pixel
    x1 = columns.get(c1 + 1)[0] + max(dx1, 0) * pixel
    y1 = rows.get(r1 + 1)[0] + max(dy1, 0) * pixel
    return x0, y0, x1 - x0, y1 - y0


def _box(
    anchor: xlio.Anchor, columns: _Axis, rows: _Axis, from_a1: bool
) -> tuple[float, float, float, float] | None:
    """Left, top, width and height in points from the range's corner; ``None``: not placed."""
    if anchor.kind == "absolute":
        if anchor.pos is None or anchor.ext is None or not from_a1:
            return None  # a position from the sheet's corner needs the range to start there
        return anchor.pos[0] / EMU, anchor.pos[1] / EMU, anchor.ext[0] / EMU, anchor.ext[1] / EMU
    if anchor.from_ is None:
        return None
    start = _at(anchor.from_, columns, rows)
    if anchor.kind == "oneCell":
        if anchor.ext is None:
            return None
        return start[0], start[1], anchor.ext[0] / EMU, anchor.ext[1] / EMU
    if anchor.to is None:
        return None
    end = _at(anchor.to, columns, rows)
    return start[0], start[1], end[0] - start[0], end[1] - start[1]


@dataclass(frozen=True, slots=True)
class Frame:
    """Where a placed picture's image is drawn: its frame before rotation, centered on the box.

    Captured on both platforms (``picture_content``): the image's crop (``a:srcRect``) selects
    the part drawn and stretches it over the frame, a negative crop leaving a transparent margin;
    the frame is flipped, then turned clockwise about the box's center; from 45 degrees it is the
    box with its width and height swapped, so that at 90 the turned image fills the box (30 and
    330 not swapped; 45, 90 and 270 swapped; 180 not). The swap's upper ends, 135 and 315, are
    unverified (no capture in this repository yet).
    """

    left: float
    top: float
    width: float
    height: float
    rotation: float
    """Degrees clockwise, from 0 up to 360."""
    flip_h: bool
    flip_v: bool
    crop: tuple[float, float, float, float]
    """Left, top, right and bottom, as fractions of the image (negative: a margin)."""


def frame(draw: PictureDraw | ShapeDraw) -> Frame:
    """The frame a picture's image or a shape is drawn in, in points as ``draw``'s box is.

    A turned shape's frame is swapped as a picture's (captured on Windows, ``drawing_layers``:
    at 60 and 90 degrees, not at 30 or 150).
    """
    rotation = draw.rotation % 360
    swapped = _swapped(rotation)
    width, height = (draw.height, draw.width) if swapped else (draw.width, draw.height)
    cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
    crop = (draw.picture.crop if isinstance(draw, PictureDraw) else None) or (0.0, 0.0, 0.0, 0.0)
    return Frame(
        cx - width / 2, cy - height / 2, width, height, rotation, draw.flip_h, draw.flip_v, crop,
    )  # fmt: skip


def point(found: Frame, u: float, v: float) -> tuple[float, float]:
    """Where the image's point (``u``, ``v``, fractions of its width and height) is drawn."""
    left, top, right, bottom = found.crop
    x = (u - left) / (1 - left - right) * found.width
    y = (v - top) / (1 - top - bottom) * found.height
    if found.flip_h:
        x = found.width - x
    if found.flip_v:
        y = found.height - y
    dx, dy = x - found.width / 2, y - found.height / 2
    turn = math.radians(found.rotation)
    cx, cy = found.left + found.width / 2, found.top + found.height / 2
    return (
        cx + dx * math.cos(turn) - dy * math.sin(turn),
        cy + dx * math.sin(turn) + dy * math.cos(turn),
    )


def reach(
    sheet: Sheet,
    columns: Callable[[int], float],
    rows: Callable[[int], float],
    from_a1: bool,
) -> tuple[int, int, int, int] | None:
    """The cells the sheet's shown pictures, shapes and controls cover, or ``None`` without one.

    First column, first row, last column and last row, 1-based; ``columns`` and ``rows`` give an
    index's size in points.

    A one-cell picture's size and an absolute one's place are walked over the sizes, clamped to
    the sheet's grid, so that no number in the file can ask for more of it.
    """
    found = None
    shown: tuple[Picture | Shape | Control, ...] = (
        *sheet.pictures,
        *(s for s in sheet.shapes if s._drawn),
        *sheet.controls,
    )
    for item in shown:
        anchor = item.anchor
        if item.hidden or getattr(item, "_group_hidden", False) or anchor is None:
            continue
        if isinstance(anchor, tuple):  # a control's VML anchor: cells and pixel offsets
            if len(anchor) != 8:
                continue
            c0 = min(max(anchor[0], 0) + 1, MAX_COLUMN)
            r0 = min(max(anchor[2], 0) + 1, MAX_ROW)
            c1 = min(max(anchor[4] + (anchor[5] > 0), 0), MAX_COLUMN)
            r1 = min(max(anchor[6] + (anchor[7] > 0), 0), MAX_ROW)
        elif anchor.kind == "absolute":
            if anchor.pos is None or anchor.ext is None or not from_a1:
                continue
            c0, x = _walk(columns, 1, anchor.pos[0] / EMU, MAX_COLUMN)
            r0, y = _walk(rows, 1, anchor.pos[1] / EMU, MAX_ROW)
            c1 = _walk(columns, c0, x + anchor.ext[0] / EMU, MAX_COLUMN, last=True)[0]
            r1 = _walk(rows, r0, y + anchor.ext[1] / EMU, MAX_ROW, last=True)[0]
        elif anchor.from_ is None:
            continue
        else:
            c0 = min(anchor.from_.column + 1, MAX_COLUMN)
            r0 = min(anchor.from_.row + 1, MAX_ROW)
            if anchor.kind == "oneCell":
                if anchor.ext is None:
                    continue
                dx = max(anchor.from_.column_offset, 0) / EMU + anchor.ext[0] / EMU
                dy = max(anchor.from_.row_offset, 0) / EMU + anchor.ext[1] / EMU
                c1 = _walk(columns, c0, dx, MAX_COLUMN, last=True)[0]
                r1 = _walk(rows, r0, dy, MAX_ROW, last=True)[0]
            elif anchor.to is None:
                continue
            else:  # a corner on a cell's edge ends the box in the cell before
                c1 = min(anchor.to.column + (anchor.to.column_offset > 0), MAX_COLUMN)
                r1 = min(anchor.to.row + (anchor.to.row_offset > 0), MAX_ROW)
        box = (c0, r0, max(c0, c1), max(r0, r1))
        found = box if found is None else (
            min(found[0], box[0]), min(found[1], box[1]),
            max(found[2], box[2]), max(found[3], box[3]),
        )  # fmt: skip
    return found


def _walk(
    size: Callable[[int], float], start: int, distance: float, end: int, last: bool = False
) -> tuple[int, float]:
    """The index ``distance`` points on from ``start``'s near edge, and how far into it.

    With ``last``, a distance that ends on an edge ends in the index before it. Sizes repeat past
    a few thousand indices (the default size past the range read), so the walk divides there.
    """
    index, left = start, max(distance, 0.0)
    for _ in range(4096):
        width = size(index)
        if left < width or (last and left <= width) or index >= end:
            return index, left
        left -= width
        index += 1
    width = size(index) or 1.0
    steps = int(left // width)
    return min(index + steps, end), left - steps * width
