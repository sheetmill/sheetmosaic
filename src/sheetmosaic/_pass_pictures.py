"""Place the sheet's pictures on the page (§4.22): ``RenderedSheet.pictures``.

Only the ``excel`` mode places them, in points. A two-cell picture's corners lie on the cell grid
plus their offsets, an offset clamped to its cell (so one into a hidden row or column, of no size,
is dropped), and a box of no width or height is not drawn; a one-cell picture lies at its corner
at its own size; an absolute one at its position from the sheet's corner. A hidden picture is not
drawn. As captured on both platforms (``picture_place``).
"""

from __future__ import annotations

import dataclasses
import math
from collections.abc import Callable
from dataclasses import dataclass
from typing import TYPE_CHECKING, Literal, TypeAlias

import xlformat
import xlio

from sheetmosaic._chart_draw import resolve as resolve_chart
from sheetmosaic._chart_layout import width as chart_text_width
from sheetmosaic._chart_model import Chart, ChartDraw
from sheetmosaic._control_draw import resolve as resolve_control
from sheetmosaic._control_model import Control, ControlDraw
from sheetmosaic._metafile import RefusedError, unwrap
from sheetmosaic._model import Row
from sheetmosaic._page import MAX_COLUMN, MAX_ROW
from sheetmosaic._picture_model import (
    Conversions,
    ConvertiblePicture,
    Image,
    Picture,
    PictureDraw,
)
from sheetmosaic._read_pictures import Loader
from sheetmosaic._rows import row_height
from sheetmosaic._shape_draw import codes as shape_codes
from sheetmosaic._shape_draw import resolve
from sheetmosaic._shape_model import GroupLevel, Shape, ShapeDraw, ShapeTextDraw, ShapeTextLine
from sheetmosaic._shape_text import FALLBACKS, lay_out
from sheetmosaic._shape_theme import NO_THEME
from sheetmosaic._slicer_draw import resolve as resolve_slicer
from sheetmosaic._slicer_model import Slicer, SlicerDraw, Timeline, TimelineDraw
from sheetmosaic._timeline_draw import resolve as resolve_timeline

if TYPE_CHECKING:
    from sheetmosaic._layout import Draft
    from sheetmosaic._model import Sheet
    from sheetmosaic._rendered import RenderedSheet

EMU = 12_700

DRAWN_TYPES = frozenset({"image/png", "image/jpeg", "image/jpg", "image/gif", "image/bmp"})
"""The content types a browser draws (with SVG, which a picture's ``svgBlip`` holds)."""
METAFILE_TYPES = frozenset({"image/x-emf", "image/emf"})
"""The content types whose bitmap the layout unwraps (``_metafile``)."""

Kind: TypeAlias = Literal["image", "linked", "format", "unread"]


_Placed: TypeAlias = "PictureDraw | ShapeDraw | ControlDraw | SlicerDraw | TimelineDraw | ChartDraw"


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
            "slicer": sum(1 for s in sheet.slicers if not s._hidden),
            "timeline": sum(1 for t in sheet.timelines if not t._hidden),
            "chart": sum(1 for c in sheet.charts if not c._hidden and c.kind is not None),
        }
    counts = {
        "picture": len(rendered.pictures),
        "picture.transform": 0,
        "picture.line": 0,
        "shape": len(rendered.shapes),
        "control": len(rendered.controls),
        "slicer": len(rendered.slicers),
        "timeline": len(rendered.timelines),
        "chart": len(rendered.charts),
        "shape.gradient": 0,
        "shape.pattern": 0,
        "shape.effect": 0,
    }
    for draw in rendered.shapes:
        for code in shape_codes(draw.shape):
            counts[code] += 1
    for shown in rendered.pictures:
        picture = shown.picture
        found: str = "image" if shown.image is not None else kind(picture)
        if shown._source == "refused":
            found = "converter_error"
        if shown._source == "converted":
            counts["picture.converted"] = counts.get("picture.converted", 0) + 1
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
    range lies on the columns and rows beyond it at their sizes (the file's, else the default),
    and the object is drawn as far as the range's edge and reported.
    """
    sheet = draft.sheet
    listed: list[Picture | Shape | Control | Slicer | Timeline | Chart] = [
        *sheet.pictures,
        *(s for s in sheet.shapes if s._drawn),
        *sheet.controls,
        *sheet.slicers,
        *sheet.timelines,
        *(c for c in sheet.charts if c.kind is not None),
    ]
    # A control with an entry in the drawing part takes its place there (captured on both
    # platforms, controls). One of VML only goes after every drawing object
    # (unverified: no capture in this repository yet).
    objects = sorted(listed, key=lambda o: math.inf if o._order is None else o._order)
    if draft.mode != "excel" or not objects:
        return
    if not draft.rows or not draft.columns:  # nothing laid out: every shown object is outside
        for item in objects:
            if not _hidden(item):
                kind = _kind(item)
                draft.notes.add(
                    f"{kind}.outside", "omitted", "not_implemented", detail=item.name or ""
                )
        return
    columns = _Axis([(c.index, c.x_pt or 0.0, 0.0 if c.hidden else c.width_pt or 0.0)
                     for c in draft.columns], _default_width(draft))  # fmt: skip
    rows = _Axis([(r.index, r.y_pt or 0.0, r.height_pt or 0.0) for r in draft.rows],
                 row_height(Row(1), sheet))  # an unlisted row  # fmt: skip
    corner = (draft.columns[0].index, draft.rows[0].index)
    placed: list[_Placed] = []
    conversions = sheet._conversions or Conversions(None)
    platform = sheet.platform.name
    for item in objects:
        if _hidden(item):
            continue
        kind = _kind(item)
        anchor = item.anchor
        box = _box(anchor, columns, rows, corner == (1, 1)) if anchor is not None else None
        if box is not None:
            if box[2] <= 0 or box[3] <= 0:
                continue  # Excel draws nothing
            left, top, width, height = box
            right, bottom = left + width, top + height
            if left >= columns.end or top >= rows.end or right <= 0 or bottom <= 0:
                box = None  # wholly past the range
            elif left < 0 or top < 0 or right > columns.end or bottom > rows.end:
                draft.notes.add(
                    f"{kind}.cut", "approximated", "not_implemented", detail=item.name or ""
                )
        if box is None:
            draft.notes.add(f"{kind}.outside", "omitted", "not_implemented", detail=item.name or "")
            continue
        if isinstance(item, Control):
            parts, text = resolve_control(item, *box, platform)
            placed.append(ControlDraw(item, *box, parts, text))
            continue
        if isinstance(item, Slicer):
            parts, text, fallback = resolve_slicer(item, *box, platform, sheet.theme_colors)
            if fallback:
                draft.notes.add("slicer.style", "approximated", "not_implemented",
                                detail=item.style)  # fmt: skip
            if item.show_header:
                draft.notes.add("slicer.header", "approximated", "not_implemented",
                                detail=item.name)  # fmt: skip
            placed.append(SlicerDraw(item, *box, parts, text))
            continue
        if isinstance(item, Chart):
            found_chart = resolve_chart(
                item, box[2], box[3], platform, item._theme or NO_THEME, sheet.regional_settings
            )
            for code, detail in found_chart.codes.items():
                draft.notes.add(code, "approximated", "not_implemented", detail=detail)
            placed.append(ChartDraw(item, *box, tuple(found_chart.parts), tuple(found_chart.text),
                                    _layout=found_chart.layout))  # fmt: skip
            continue
        if isinstance(item, Timeline):
            parts, text, fallback = resolve_timeline(
                item, *box, platform, sheet.theme_colors, sheet.regional_settings
            )
            if fallback:
                draft.notes.add("timeline.style", "approximated", "not_implemented",
                                detail=item.style)  # fmt: skip
            draft.notes.add("timeline.parts", "approximated", "not_implemented",
                            detail=item.name)  # fmt: skip
            placed.append(TimelineDraw(item, *box, parts, text))
            continue
        groups = item._groups
        if isinstance(item, Shape) and item._diagram is not None:
            groups = (*groups, _in_frame(item._diagram, item._drawing_extent, box))
        place = _member(box, groups, item.rotation, item.flip_h, item.flip_v)
        if isinstance(item, Picture):
            found_image = _unwrapped(item, conversions, platform)
            if found_image is None:
                placed.append(PictureDraw(item, *place, crop=item.crop))
            else:
                image, at = found_image
                placed.append(PictureDraw(item, *place, image, _crop(item.crop, at),
                                          _source="unwrapped"))  # fmt: skip
        else:
            swapped = _swapped(place[4])
            w, h = (place[3], place[2]) if swapped else (place[2], place[3])
            found = resolve(item, w, h, sheet.platform.name)
            shape_text = None
            if item._body is not None:
                level = place[4] % 360 == 0
                center = place[1] + place[3] / 2 if level else None
                shape_text, reasons = _text(item, w, h, center, sheet.platform)
                for reason in sorted(reasons):
                    draft.notes.add("shape.text", "approximated", "not_implemented",
                                    detail=FALLBACKS[reason],
                                    context={"fallback": reason})  # fmt: skip
            placed.append(ShapeDraw(item, *place, found.parts, found.shadow, found.glow,
                                    found.inner_shadow, found.reflection, shape_text))  # fmt: skip
    if sheet.charts:  # the chart texts measured go with the layout
        chart_text_width.cache_clear()
    if conversions.converter is not None:
        placed = _converted(placed, conversions)
    draft.extra["pictures"] = tuple(d for d in placed if isinstance(d, PictureDraw))
    draft.extra["shapes"] = tuple(d for d in placed if isinstance(d, ShapeDraw))
    draft.extra["controls"] = tuple(d for d in placed if isinstance(d, ControlDraw))
    draft.extra["slicers"] = tuple(d for d in placed if isinstance(d, SlicerDraw))
    draft.extra["timelines"] = tuple(d for d in placed if isinstance(d, TimelineDraw))
    draft.extra["charts"] = tuple(d for d in placed if isinstance(d, ChartDraw))
    draft.extra["objects"] = tuple(placed)


def _in_frame(
    found: tuple[float, float, float, float],
    extent: tuple[float, float, float, float] | None,
    box: tuple[float, ...],
) -> GroupLevel:
    """A diagram's shape as a member of its frame, its box as fractions of the frame's box.

    The box is in points from the frame's top left, at its saved size, the saved drawing
    centered in the frame. Excel for Windows draws the saved drawing as saved, centered in a
    frame of the size it was saved for; Excel for Mac, whose columns are wider, lays the diagram
    out again for its own frame: a cycle, an org chart, a Venn diagram and picture blocks at
    their size, centered, as here; a list or a process stretched across the wider frame, which
    the layout does not do (captured, ``smartart``).
    """
    left, top, width, height = found
    w, h = box[2] or 1.0, box[3] or 1.0
    if extent is not None:
        left += w / 2 - (extent[0] + extent[2]) / 2
        top += h / 2 - (extent[1] + extent[3]) / 2
    return (left / w, top / h, width / w, height / h), 0.0, False, False, 1.0


def _text(
    item: Shape, w: float, h: float, center: float | None, platform: xlformat.Platform
) -> tuple[ShapeTextDraw, frozenset[str]]:
    """A shape's text laid out in its box, or a diagram's shape's in its own text box.

    A diagram's shape keeps its text's box apart from its own (``dsp:txXfrm``): the text is
    laid out there, then moved by the text box's center's offset from the shape's in the shape's
    own frame (``center`` the shape's center's distance below the range's top, ``None`` for
    turned text).
    """
    assert item._body is not None
    if item._text_box is None or item._diagram is None:
        return lay_out(item._body, w, h, platform, center)
    tx, ty, tw, th = item._text_box
    sx, sy, sw, sh = item._diagram
    dx, dy = tx + tw / 2 - (sx + sw / 2), ty + th / 2 - (sy + sh / 2)
    found, reasons = lay_out(item._body, tw, th, platform, None if center is None else center + dy)
    return _moved(found, dx, dy), reasons


def _moved(text: ShapeTextDraw, dx: float, dy: float) -> ShapeTextDraw:
    """The text's frame moved by ``dx``, ``dy`` points in its own frame."""
    lines = []
    for line in text.lines:
        runs = tuple(
            dataclasses.replace(run, x=run.x + dx, y=run.y + dy,
                    clip=(run.clip[0] + dx, run.clip[1] + dy, run.clip[2] + dx, run.clip[3] + dy))
            for run in line.runs
        )  # fmt: skip
        lines.append(ShapeTextLine(line.x + dx, line.baseline + dy, runs))
    return dataclasses.replace(text, left=text.left + dx, top=text.top + dy, lines=tuple(lines))


def _key(picture: Picture) -> object:
    """An image part's key in the book's ``Conversions``: its part name, else the image."""
    loader = picture._load
    return loader._embed if isinstance(loader, Loader) else id(picture.image)


def _bytes(picture: Picture) -> Image | None:
    """A picture's image, or ``None`` where it has none or its book is closed."""
    image = picture.image
    if image is None and picture._load is not None:
        try:
            image = picture._load()
        except ValueError:  # the book is closed: the picture stays unread
            image = None
    return image


def _unwrapped(
    picture: Picture, conversions: Conversions, platform: str = "windows"
) -> tuple[Image, tuple[float, float, float, float]] | None:
    """The bitmap a metafile picture wraps and where it lies in the frame, or ``None``.

    An EMF that draws one bitmap and nothing else (``_metafile``) is drawn as that bitmap, at
    its place in the metafile's frame; any other metafile stays ``picture.format``. Each image
    part is unwrapped once (``done``, by its part): pictures share them.
    """
    if kind(picture) != "format" or (picture.content_type or "").lower() not in METAFILE_TYPES:
        return None
    key = ("unwrapped", platform, _key(picture))
    if key in conversions.unwrapped:
        return conversions.unwrapped[key]
    image = _bytes(picture)
    found = None
    if image is not None:
        try:
            bitmap = unwrap(image.data, scaled_extents=platform != "mac")
        except RefusedError:
            pass
        else:
            found = Image("image/png", bitmap.png), bitmap.place
    conversions.unwrapped[key] = found
    return found


def _converted(
    placed: list[_Placed],
    conversions: Conversions,
) -> list[_Placed]:
    """The placed objects, with the caller's converter's image where a browser draws none.

    An image part is converted once a book, at the largest box its pictures have on the sheet.

    What the converter raises, or returns that is not an image a browser draws, keeps the
    empty box and is reported (``picture.converter_error``); ``None`` keeps it unreported
    (``picture.format``).
    """
    sizes: dict[object, tuple[float, float]] = {}
    for draw in placed:
        if isinstance(draw, PictureDraw) and draw.image is None and kind(draw.picture) == "format":
            w, h = sizes.get(_key(draw.picture), (0.0, 0.0))
            sizes[_key(draw.picture)] = (max(w, draw.width), max(h, draw.height))
    out: list[_Placed] = []
    for draw in placed:
        if not isinstance(draw, PictureDraw) or _key(draw.picture) not in sizes or (
                draw.image is not None):  # fmt: skip
            out.append(draw)
            continue
        key = _key(draw.picture)
        if key not in conversions.done:
            conversions.done[key] = _convert(draw.picture, sizes[key], conversions)
        image, source = conversions.done[key]
        out.append(dataclasses.replace(draw, image=image, _source=source))
    return out


def _convert(
    picture: Picture, size: tuple[float, float], conversions: Conversions
) -> tuple[Image | None, str]:
    """The converter's image for ``picture``'s part and where it comes from."""
    image = _bytes(picture)
    converter = conversions.converter
    if image is None or converter is None:
        return None, "own"
    loader = picture._load
    part = loader._embed if isinstance(loader, Loader) else None
    given = ConvertiblePicture(image.data, picture.content_type or "", size[0], size[1], part)
    try:
        found = converter(given)
    except Exception:  # the caller's code: reported, never raised through
        return None, "refused"
    if found is None:
        return None, "own"
    if not isinstance(found, Image) or drawn_type(found) is None:
        return None, "refused"
    return Image(drawn_type(found), found.data), "converted"


_MAGIC = (
    (b"\x89PNG\r\n\x1a\n", "image/png"),
    (b"\xff\xd8\xff", "image/jpeg"),
    (b"GIF87a", "image/gif"),
    (b"GIF89a", "image/gif"),
    (b"BM", "image/bmp"),
)


def drawn_type(image: Image) -> str | None:
    """The type a browser draws ``image`` as, from its bytes, or ``None`` for none.

    An SVG is told by its declared type and an ``<svg`` element near its start.
    """
    data = image.data
    if not isinstance(data, bytes | bytearray) or not data:
        return None
    found = next((t for magic, t in _MAGIC if data.startswith(magic)), None)
    if found is not None:
        return found
    if (image.media_type or "").lower() == "image/svg+xml" and b"<svg" in bytes(data[:4096]):
        return "image/svg+xml"
    return None


def _crop(
    own: tuple[float, float, float, float] | None, place: tuple[float, float, float, float]
) -> tuple[float, float, float, float]:
    """The crop of a metafile's bitmap that shows what the picture's ``own`` crop shows.

    ``place`` is where the bitmap lies in the metafile's frame: left, top, right and bottom as
    fractions of the frame.
    """
    left, top, right, bottom = own or (0.0, 0.0, 0.0, 0.0)
    x0, y0, x1, y1 = place
    return (
        (left - x0) / (x1 - x0),
        (top - y0) / (y1 - y0),
        (x1 - 1 + right) / (x1 - x0),
        (y1 - 1 + bottom) / (y1 - y0),
    )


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
    its anchor's box, a flip mirrors the members' places). A group inside a group turned 45 to 135
    or 225 to 315 degrees takes its parent's scales swapped (points per unit of child space
    across and down), as a turned object's anchor holds its box swapped (captured on both
    platforms, ``group_nesting``). The box returned is the one whose
    frame (``frame``) is the member's.
    """
    left, top, width, height = box
    own: Orientation = (rotation % 360, flip_h, flip_v)
    if not groups:
        return left, top, width, height, *own
    cx, cy = left + width / 2, top + height / 2
    outer: Orientation = (groups[0][1] % 360, groups[0][2], groups[0][3])
    w, h = (height, width) if _swapped(outer[0]) else (width, height)
    for k, (fraction, *_, aspect) in enumerate(groups):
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
        inner = groups[k + 1] if k + 1 < len(groups) else None
        if inner is not None and _swapped(inner[1] % 360) and w > 0 and h > 0:
            # a group turned a quarter takes its parent's scales swapped, as an anchor's box is
            ratio = h / w * aspect
            w, h = fw * w * ratio, fh * h / ratio
        else:
            w, h = fw * w, fh * h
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


def _kind(item: Picture | Shape | Control | Slicer | Timeline | Chart) -> str:
    if isinstance(item, Chart):
        return "chart"
    if isinstance(item, Picture):
        return "picture"
    if isinstance(item, Shape):
        return "shape"
    if isinstance(item, Slicer):
        return "slicer"
    return "timeline" if isinstance(item, Timeline) else "control"


def _hidden(item: object) -> bool:
    return bool(getattr(item, "hidden", False) or getattr(item, "_hidden", False)
                or getattr(item, "_group_hidden", False))  # fmt: skip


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
    crop = draw.crop if isinstance(draw, PictureDraw) else None
    crop = crop or (0.0, 0.0, 0.0, 0.0)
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
    """The cells the sheet's shown objects cover (pictures to charts), or ``None`` without one.

    First column, first row, last column and last row, 1-based; ``columns`` and ``rows`` give an
    index's size in points.

    A one-cell picture's size and an absolute one's place are walked over the sizes, clamped to
    the sheet's grid, so that no number in the file can ask for more of it.
    """
    found = None
    shown: tuple[Picture | Shape | Control | Slicer | Timeline | Chart, ...] = (
        *sheet.pictures,
        *(s for s in sheet.shapes if s._drawn),
        *sheet.controls,
        *sheet.slicers,
        *sheet.timelines,
        *(c for c in sheet.charts if c.kind is not None),
    )
    for item in shown:
        anchor = item.anchor
        if _hidden(item) or anchor is None:
            continue
        if anchor.kind == "absolute":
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
