"""Pictures and shapes over the cells (§4.22), in z-order.

A picture is an absolutely placed ``<img>`` with a ``data:`` URI, a shape an inline SVG. The
layout has placed each object's box (``RenderedSheet.objects``); here it is snapped to the
page's pixels and drawn in z-order (document order), inside a box over the cells that cuts what
lies past the range. A picture's SVG version is drawn where it has one, as Excel draws it; an
SVG in ``<img>`` runs no script. A cropped, rotated or flipped picture's image is drawn in its
frame (``_pass_pictures.frame``) by a CSS transform; a picture's outline is not drawn yet (the
census reports it). A picture with nothing a browser can draw (linked, never fetched;
EMF, WMF or TIFF; an image that cannot be read) is a placeholder box of its size. A shape is
drawn as the layout resolved it: its path flipped and turned about its box's center, its fill,
outline and arrowheads, and its shadow under it, blurred by a CSS filter.
"""

from __future__ import annotations

import base64
import html
from typing import TYPE_CHECKING, TextIO

from sheetmosaic._pass_pictures import DRAWN_TYPES, frame, kind, transformed
from sheetmosaic._picture_model import Image, PictureDraw
from sheetmosaic._shape_draw import ends
from sheetmosaic._shape_model import Paint, PathCommand, ShapeDraw
from sheetmosaic._sparkline_model import SparklineDraw

if TYPE_CHECKING:
    from sheetmosaic.backends.html._table import Page

_MAGIC = (
    (b"\x89PNG\r\n\x1a\n", "image/png"),
    (b"\xff\xd8\xff", "image/jpeg"),
    (b"GIF87a", "image/gif"),
    (b"GIF89a", "image/gif"),
    (b"BM", "image/bmp"),
)

_DECLARED = {t: "image/jpeg" if t == "image/jpg" else t for t in DRAWN_TYPES}
"""A declared content type a browser draws → the type the URI states."""


def write(page: Page, out: TextIO, window: tuple[float, float] | None = None) -> None:
    """Write the pictures over the cells; ``window`` as for ``Page.write``."""
    sheet = page.sheet
    objects = sheet.objects or sheet.pictures
    if not objects and not sheet.sparklines:
        return
    left, top = page.x(0), page.y(0)
    marks = []
    if sheet.sparklines:  # in the cells' layer, under every drawn object
        marks.append(
            _sparklines(sheet.sparklines, 4 / 3 * page.zoom / 100, window, left, top, page)
        )
    for draw in objects:
        x, y = page.x(draw.left), page.y(draw.top)
        if window is not None and not (x < window[0] and y < window[1]):
            continue
        width = page.x(draw.left + draw.width) - x
        height = page.y(draw.top + draw.height) - y
        if width <= 0 or height <= 0:
            continue
        box = f"left:{x - left}px;top:{y - top}px;width:{width}px;height:{height}px"
        scale = 4 / 3 * page.zoom / 100
        mark = (
            _picture(draw, box, scale)
            if isinstance(draw, PictureDraw)
            else _shape(draw, box, scale)
        )
        if mark:
            marks.append(mark)
    if not marks:
        return
    last = sheet.rows[-1]
    width = page.x(sheet.width_pt) - left
    height = page.y((last.y_pt or 0.0) + (last.height_pt or 0.0)) - top
    out.write(
        f'<div class="sm-pictures" style="left:{left}px;top:{top}px;'
        f'width:{width}px;height:{height}px">{"".join(marks)}</div>'
    )


def _picture(draw: PictureDraw, box: str, scale: float) -> str:
    """One picture's markup; ``scale`` is the page's pixels a point."""
    picture = draw.picture
    alt = html.escape(picture.description or "", quote=True)
    source = _source(draw) if kind(picture) == "image" else None
    if source is None:
        return f'<div class="sm-picture sm-placeholder" title="{alt}" style="{box}"></div>'
    if not transformed(picture) and not _turned(draw):
        return f'<img class="sm-picture" alt="{alt}" src="{source}" style="{box}">'
    # The frame, flipped and then turned about its center (CSS applies the last first), cuts the
    # image, which the crop moves and stretches (layout's ``frame``).
    found = frame(draw)
    left, top, right, bottom = found.crop
    width, height = found.width * scale, found.height * scale
    image_w, image_h = width / (1 - left - right), height / (1 - top - bottom)
    turn = []
    if found.rotation:
        turn.append(f"rotate({found.rotation:g}deg)")
    if found.flip_h or found.flip_v:
        turn.append(f"scale({-1 if found.flip_h else 1},{-1 if found.flip_v else 1})")
    transform = f";transform:{' '.join(turn)}" if turn else ""
    return (
        f'<div class="sm-picture" style="{box}">'
        f'<div class="sm-frame" style="left:{_px((found.left - draw.left) * scale)}px;'
        f"top:{_px((found.top - draw.top) * scale)}px;width:{_px(width)}px;"
        f'height:{_px(height)}px{transform}">'
        f'<img class="sm-image" alt="{alt}" src="{source}" style="left:{_px(-left * image_w)}px;'
        f'top:{_px(-top * image_h)}px;width:{_px(image_w)}px;height:{_px(image_h)}px">'
        "</div></div>"
    )


def _sparklines(
    draws: tuple[SparklineDraw, ...],
    scale: float,
    window: tuple[float, float] | None,
    left: float,
    top: float,
    page: Page,
) -> str:
    """Every sparkline in one SVG over the range, as the layout resolved it (§4.24)."""
    parts = []
    for draw in draws:
        if window is not None and not (
            page.x(draw.left) < window[0] and page.y(draw.top) < window[1]
        ):
            continue
        if draw.axis is not None:
            level, start, end, color = draw.axis
            parts.append(
                f'<line x1="{_px(start * scale)}" y1="{_px(level * scale)}" '
                f'x2="{_px(end * scale)}" y2="{_px(level * scale)}" '
                f'stroke="#{color}" stroke-width="{_px(scale * 0.75)}"/>'
            )
        parts.extend(
            f'<rect x="{_px(bar.left * scale)}" y="{_px(bar.top * scale)}" '
            f'width="{_px(bar.width * scale)}" height="{_px(bar.height * scale)}" '
            f'fill="#{bar.color}"/>'
            for bar in draw.bars
        )
        for line in draw.lines:
            points = " ".join(f"{_px(x * scale)},{_px(y * scale)}" for x, y in line)
            parts.append(
                f'<polyline points="{points}" fill="none" stroke="#{draw.color}" '
                f'stroke-width="{_px(draw.line_width * scale)}" stroke-linejoin="round"/>'
            )
        parts.extend(
            f'<rect x="{_px((mark.x - mark.size / 2) * scale)}" '
            f'y="{_px((mark.y - mark.size / 2) * scale)}" width="{_px(mark.size * scale)}" '
            f'height="{_px(mark.size * scale)}" fill="#{mark.color}"/>'
            for mark in draw.markers
        )
    return f'<svg class="sm-sparklines" overflow="visible">{"".join(parts)}</svg>'


def _turned(draw: PictureDraw | ShapeDraw) -> bool:
    """Whether the object is drawn turned or flipped (its own, or its groups')."""
    return draw.rotation % 360 != 0 or draw.flip_h or draw.flip_v


def _shape(draw: ShapeDraw, box: str, scale: float) -> str:
    """One shape's markup: an SVG of its path, fill, outline and ends, its shadow under it.

    The path is flipped and turned about the box's center; the shadow is another SVG, moved and
    blurred. The layout resolved every color and size (``ShapeDraw``); the arrowheads' outlines
    come from the layout's ``ends``. A shape with nothing to draw writes nothing.
    """
    if draw.fill is None and draw.line is None and draw.shadow is None:
        return ""
    cx, cy = draw.width / 2 * scale, draw.height / 2 * scale
    turn = f"translate({_px(cx)} {_px(cy)})"
    if draw.rotation % 360:
        turn += f" rotate({draw.rotation % 360:g})"
    if draw.flip_h or draw.flip_v:
        turn += f" scale({-1 if draw.flip_h else 1} {-1 if draw.flip_v else 1})"
    marks = []
    shadow = draw.shadow
    if shadow is not None:
        found = _marks(draw, scale, Paint(shadow.paint.color))
        blur = f"filter:blur({_px(shadow.blur * scale)}px);" if shadow.blur > 0 else ""
        marks.append(
            f'<svg class="sm-shade" style="left:{_px(shadow.dx * scale)}px;'
            f'top:{_px(shadow.dy * scale)}px;{blur}opacity:{shadow.paint.alpha:g}" '
            f'overflow="visible"><g transform="{turn}">{found}</g></svg>'
        )
    marks.append(
        f'<svg class="sm-draw" overflow="visible"><g transform="{turn}">'
        f"{_marks(draw, scale)}</g></svg>"
    )
    return f'<div class="sm-shape" style="{box}">{"".join(marks)}</div>'


def _marks(draw: ShapeDraw, scale: float, over: Paint | None = None) -> str:
    """The shape's fill, outline and ends, each in its paint or all in ``over`` (a shadow)."""
    parts = []
    path = _d(draw.path, scale)
    if draw.fill is not None:
        parts.append(f'<path d="{path}" {_paint("fill", over or draw.fill)} stroke="none"/>')
    line = draw.line
    if line is None:
        return "".join(parts)
    stroked, shapes = ends(draw.path, line)
    lined = _paint("stroke", over or line.paint)
    style = (
        f'stroke-width="{_px(line.width * scale)}" stroke-linecap="{_CAP[line.cap]}" '
        f'stroke-linejoin="{line.join}"'
    )
    if line.dash:
        style += f' stroke-dasharray="{" ".join(_px(d * scale) for d in line.dash)}"'
    parts.append(f'<path d="{_d(stroked, scale)}" fill="none" {lined} {style}/>')
    filled = _paint("fill", over or line.paint)
    for outline, values in shapes:
        points = " ".join(_px(v * scale) for v in values)
        if outline == "polygon":
            parts.append(f'<polygon points="{points}" {filled}/>')
        elif outline == "polyline":
            parts.append(
                f'<polyline points="{points}" fill="none" {lined} '
                f'stroke-width="{_px(line.width * scale)}" stroke-linejoin="miter"/>'
            )
        else:
            x, y, rx, ry, angle = values
            parts.append(
                f'<ellipse cx="{_px(x * scale)}" cy="{_px(y * scale)}" rx="{_px(rx * scale)}" '
                f'ry="{_px(ry * scale)}" transform="rotate({angle:.4g} {_px(x * scale)} '
                f'{_px(y * scale)})" {filled}/>'
            )
    return "".join(parts)


_CAP = {"flat": "butt", "round": "round", "square": "square"}
_LETTERS = {"move": "M", "line": "L", "cubic": "C", "close": "Z"}


def _d(path: tuple[PathCommand, ...], scale: float) -> str:
    return " ".join(
        _LETTERS[command] + " ".join(_px(v * scale) for v in values) for command, values in path
    )


def _paint(what: str, paint: Paint) -> str:
    alpha = f' {what}-opacity="{paint.alpha:g}"' if paint.alpha < 1 else ""
    return f'{what}="#{paint.color}"{alpha}'


def _px(value: float) -> str:
    return f"{round(value, 2) or 0.0:g}"  # never -0


def _source(draw: PictureDraw) -> str | None:
    """The picture's ``data:`` URI, or ``None`` when its image cannot be read or drawn."""
    picture = draw.picture
    image: Image | None = picture.image
    if image is None and picture._load is not None:
        try:
            image = picture._load()
        except ValueError:  # the book closed after kind() looked
            return None
    if image is None:
        return None
    if image.svg is not None:
        return _uri("image/svg+xml", image.svg)
    media_type = next((t for magic, t in _MAGIC if image.data.startswith(magic)), None)
    if media_type is None:  # the declared type, as one of ours: no text of the file's
        media_type = _DECLARED.get((image.media_type or "").lower())
    if media_type is None:
        return None
    return _uri(media_type, image.data)


def _uri(media_type: str, data: bytes) -> str:
    return f"data:{media_type};base64,{base64.b64encode(data).decode('ascii')}"
