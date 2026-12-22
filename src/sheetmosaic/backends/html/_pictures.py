"""Pictures and shapes over the cells (§4.22), in z-order.

A picture is an absolutely placed ``<img>`` with a ``data:`` URI, a shape an inline SVG. The
layout has placed each object's box (``RenderedSheet.objects``); here it is snapped to the
page's pixels and drawn in z-order (document order), inside a box over the cells that cuts what
lies past the range. A picture's SVG version is drawn where it has one, as Excel draws it; an
SVG in ``<img>`` runs no script. A cropped, rotated or flipped picture's image is drawn in its
frame (``_pass_pictures.frame``) by a CSS transform; a picture's outline is not drawn yet (the
census reports it). An EMF that wraps one bitmap is drawn as the bitmap the layout unwrapped
(``PictureDraw.image``, in its frame by ``PictureDraw.crop``), and so is what the caller's
converter gave. A picture with nothing a browser
can draw (linked, never fetched; any other EMF, WMF or TIFF; an image that cannot be read) is a
placeholder box of its size. A shape is
drawn as the layout resolved it: its path flipped and turned about its box's center, its fill,
outline and arrowheads, and its shadow under it, blurred by a CSS filter.
"""

from __future__ import annotations

import base64
import html
import itertools
import math
from collections.abc import Callable
from html import escape
from typing import TYPE_CHECKING, TextIO

from sheetmosaic._chart_model import ChartDraw
from sheetmosaic._control_model import ControlDraw
from sheetmosaic._pass_pictures import DRAWN_TYPES, frame, kind
from sheetmosaic._picture_model import Image, PictureDraw
from sheetmosaic._shape_draw import ends
from sheetmosaic._shape_model import (
    GradientDraw,
    LineDraw,
    Paint,
    PathCommand,
    PathDraw,
    ShapeDraw,
)
from sheetmosaic._slicer_model import SlicerDraw, TimelineDraw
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
        if isinstance(draw, PictureDraw):
            mark = _picture(draw, box, scale)
        elif isinstance(draw, ControlDraw):
            mark = _control(draw, box, scale, page)
        elif isinstance(draw, SlicerDraw | TimelineDraw):
            mark = _slicer(draw, box, scale, _ids(page))
        elif isinstance(draw, ChartDraw):
            mark = _chart(draw, box, scale, page)
        else:
            mark = _shape(draw, box, scale, _ids(page))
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
    drawn = draw.image is not None or kind(picture) == "image"
    source = _source(draw) if drawn else None
    if source is None:
        return f'<div class="sm-picture sm-placeholder" title="{alt}" style="{box}"></div>'
    whole = draw.crop is None or not any(draw.crop)
    if whole and picture.rotation % 360 == 0 and not (picture.flip_h or picture.flip_v) and (
            not _turned(draw)):  # fmt: skip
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


def _ids(page: Page) -> Callable[[], str]:
    """The page's next id for a shape's gradient, filter, mask or clip.

    Unique on the page, its copies for frozen panes and the workbook page's other sheets included.
    """
    counter = page.__dict__.setdefault("shape_ids", itertools.count())
    prefix = f"sm-{page.tag}s"
    return lambda: f"{prefix}{next(counter)}"


def _shape(draw: ShapeDraw, box: str, scale: float, ids: Callable[[], str]) -> str:
    """One shape's markup: SVGs of its shadow, glow and reflection, then of itself.

    The path is flipped and turned about the box's center. The shadow is the shape's silhouette
    moved and blurred by a CSS filter; the glow its silhouette under an SVG filter (blurred, the
    coverage multiplied by its gain); the reflection its fill mirrored about the frame's bottom,
    blurred and faded by a mask; the inner shadow the shape's outside moved, blurred and kept
    inside by a filter, over the fill. The layout resolved every color, size and gradient
    (``ShapeDraw``); the arrowheads' outlines come from the layout's ``ends``. Its text is drawn
    over it, turned with it but not flipped (``_shape_text``). A shape with nothing to draw
    writes nothing.
    """
    drawn = any(p.fill is not None or p.line is not None for p in draw.parts)
    if not drawn and draw.shadow is None and draw.glow is None and draw.text is None:
        return ""
    cx, cy = draw.width / 2 * scale, draw.height / 2 * scale
    turn = f"translate({_px(cx)} {_px(cy)})"
    if draw.rotation % 360:
        turn += f" rotate({draw.rotation % 360:g})"
    if draw.flip_h or draw.flip_v:
        turn += f" scale({-1 if draw.flip_h else 1} {-1 if draw.flip_v else 1})"
    reach = _reach(draw, scale)
    marks = []
    shadow = draw.shadow
    if shadow is not None:
        found = _marks(draw, scale, ids, Paint(shadow.paint.color))
        blur = f"filter:blur({_px(shadow.blur * scale)}px);" if shadow.blur > 0 else ""
        marks.append(
            f'<svg class="sm-shade" style="left:{_px(shadow.dx * scale)}px;'
            f'top:{_px(shadow.dy * scale)}px;{blur}opacity:{shadow.paint.alpha:g}" '
            f'overflow="visible"><g transform="{turn}">{found}</g></svg>'
        )
    glow = draw.glow
    if glow is not None:
        key = ids()
        gain = f'<feFuncA type="linear" slope="{glow.gain:g}"/>'
        marks.append(
            f'<svg class="sm-glow" style="opacity:{glow.paint.alpha:g}" overflow="visible">'
            f'<defs><filter id="{key}" {reach} color-interpolation-filters="sRGB">'
            f'<feGaussianBlur stdDeviation="{_px(glow.blur * scale)}"/>'
            f"<feComponentTransfer>{gain}</feComponentTransfer></filter></defs>"
            f'<g transform="{turn}"><g filter="url(#{key})">'
            f"{_marks(draw, scale, ids, Paint(glow.paint.color))}</g></g></svg>"
        )
    if draw.reflection is not None and draw._fill is not None:
        marks.append(_reflection(draw, scale, ids, turn, reach))
    marks.append(
        f'<svg class="sm-draw" overflow="visible"><g transform="{turn}">'
        f"{_marks(draw, scale, ids, inner=reach)}</g></svg>"
    )
    if draw.text is not None and draw.text.lines:
        marks.append(_shape_text(draw, scale, ids))
    return f'<div class="sm-shape" style="{box}">{"".join(marks)}</div>'


def _shape_text(draw: ShapeDraw, scale: float, ids: Callable[[], str]) -> str:
    """A shape's text: each run where the layout put it, in the text's frame (``ShapeTextDraw``).

    The frame's origin is the box's center, turned with the shape and then by the text's own
    rotation; text the shape cuts is clipped to its text box. Each run is stretched or narrowed to
    the width the layout measured, so that a face drawn in another font keeps Excel's lines.
    """
    text = draw.text
    assert text is not None
    cx, cy = draw.width / 2 * scale, draw.height / 2 * scale
    turn = f"translate({_px(cx)} {_px(cy)})"
    if (draw.rotation + text.rotation) % 360:
        turn += f" rotate({(draw.rotation + text.rotation) % 360:g})"
    defs, clip = "", ""
    runs = [run for line in text.lines for run in line.runs]
    if text.clip and runs:
        x0, y0, x1, y1 = runs[0].clip
        key = ids()
        rect = (
            f'x="{_px(x0 * scale)}" y="{_px(y0 * scale)}" '
            f'width="{_px((x1 - x0) * scale)}" height="{_px((y1 - y0) * scale)}"'
        )
        defs = f'<defs><clipPath id="{key}"><rect {rect}/></clipPath></defs>'
        clip = f' clip-path="url(#{key})"'
    marks = []
    for run in runs:
        font = run.font
        style = [f"font-family:{_family(font.name)}", f"font-size:{_px(font.size * scale)}px"]
        if font.bold:
            style.append("font-weight:bold")
        if font.italic:
            style.append("font-style:italic")
        lines = [
            n for n, on in (("underline", font.underline), ("line-through", font.strike)) if on
        ]
        if lines:
            style.append(f"text-decoration:{' '.join(lines)}")
        color = f"#{run.color}" if run.color else "#000000"
        fit = (
            f' textLength="{_px(run.width * scale)}" lengthAdjust="spacingAndGlyphs"'
            if run.width > 0
            else ""
        )
        marks.append(
            f'<text x="{_px(run.x * scale)}" y="{_px(run.y * scale)}"{fit} '
            f'style="{";".join(style)}" fill="{color}" xml:space="preserve">'
            f"{escape(run.text)}</text>"
        )
    return (
        f'<svg class="sm-draw" overflow="visible">{defs}<g transform="{turn}"><g{clip}>'
        f"{''.join(marks)}</g></g></svg>"
    )


def _control(draw: ControlDraw, box: str, scale: float, page: Page) -> str:
    """A form control's markup: an SVG of its parts, back to front, and its text.

    The layout resolved every part (``ControlDraw.parts``, in points from the box's corner) and
    placed each run of text in sheet points (``ControlDraw.text``).
    """
    shapes = "".join(_part(part, scale) for part in draw.parts)
    runs = []
    for run in draw.text:
        x = (run.x - draw.left) * scale
        y = (run.y - draw.top) * scale
        weight = "font-weight:bold;" if run.font.bold else ""
        slant = "font-style:italic;" if run.font.italic else ""
        color = f"#{run.color}" if run.color else "#000000"
        runs.append(
            f'<text x="{_px(x)}" y="{_px(y)}" style="font-family:{_family(run.font.name)};'
            f'font-size:{_px(run.font.size * scale)}px;{weight}{slant}" fill="{color}">'
            f"{escape(run.text)}</text>"
        )
    return (
        f'<div class="sm-control" style="{box}"><svg class="sm-draw" overflow="hidden" '
        f'width="100%" height="100%">{shapes}{"".join(runs)}</svg></div>'
    )


def _slicer(draw: SlicerDraw | TimelineDraw, box: str, scale: float, ids: Callable[[], str]) -> str:
    """A slicer's or a timeline's markup: an SVG of its parts, back to front, and its text.

    The layout resolved every part (in points from the box's corner, a gradient's points too)
    and placed each run of text in sheet points, clipped to its button or band.
    """
    defs, marks = [], []
    for part in draw.parts:
        found = _fill(part.path, part.fill, scale, ids, None)
        defs.append(found[0])
        marks.append(found[1])
    for run in draw.text:
        x0, y0, w, h = run.clip
        clip = ids()
        defs.append(
            f'<clipPath id="{clip}"><rect x="{_px((x0 - draw.left) * scale)}" '
            f'y="{_px((y0 - draw.top) * scale)}" width="{_px(w * scale)}" '
            f'height="{_px(h * scale)}"/></clipPath>'
        )
        weight = "font-weight:bold;" if run.font.bold else ""
        color = f"#{run.color}" if run.color else "#000000"
        marks.append(
            f'<text x="{_px((run.x - draw.left) * scale)}" y="{_px((run.y - draw.top) * scale)}" '
            f'clip-path="url(#{clip})" style="font-family:{_family(run.font.name)};'
            f'font-size:{_px(run.font.size * scale)}px;{weight}" fill="{color}">'
            f"{escape(run.text)}</text>"
        )
    kind = "sm-slicer" if isinstance(draw, SlicerDraw) else "sm-timeline"
    return (
        f'<div class="{kind}" style="{box}"><svg class="sm-draw" overflow="hidden" '
        f'width="100%" height="100%"><defs>{"".join(defs)}</defs>{"".join(marks)}</svg></div>'
    )


def _chart(draw: ChartDraw, box: str, scale: float, page: Page) -> str:
    """A chart's markup: an SVG of its parts, back to front, then its text (§4.27).

    The layout resolved every part (in points from the box's corner) and placed each line of
    text by its anchor and baseline. Each line is drawn in the face the fitting rule chooses for
    its font (``Page.face``) and fitted to Excel's width with ``textLength`` whatever the face.
    """
    marks = []
    for part in draw.parts:
        if isinstance(part.fill, Paint):
            marks.append(f'<path d="{_d(part.path, scale)}" {_paint("fill", part.fill)}/>')
        if part.line is not None:
            marks.append(_stroke(part.path, part.line, scale, None))
    for line in draw.text:
        font = line.font
        face = page.face(font.name)
        page.uses(face, font, line.text)
        style = [f"font-family:{face.family}",
                 f"font-size:{_px(font.size * scale)}px"]  # fmt: skip
        if font.bold:
            style.append("font-weight:bold")
        if font.italic:
            style.append("font-style:italic")
        x, y = _px(line.x * scale), _px(line.y * scale)
        turn = f' transform="rotate({-line.angle:g} {x} {y})"' if line.angle else ""
        fit = (
            f' textLength="{_px(line.width * scale)}" lengthAdjust="spacingAndGlyphs"'
            if line.width > 0
            else ""
        )
        marks.append(
            f'<text x="{x}" y="{y}" text-anchor="{line.anchor}"{fit}{turn} '
            f'style="{";".join(style)}" fill="#{font.color or "000000"}" xml:space="preserve">'
            f"{escape(line.text)}</text>"
        )
    return (
        f'<div class="sm-chart" style="{box}"><svg class="sm-draw" overflow="hidden" '
        f'width="100%" height="100%">{"".join(marks)}</svg></div>'
    )


def _part(part: PathDraw, scale: float) -> str:
    fill = _paint("fill", part.fill) if isinstance(part.fill, Paint) else 'fill="none"'
    line = ""
    if part.line is not None:
        line = f' {_paint("stroke", part.line.paint)} stroke-width="{_px(part.line.width * scale)}"'
    return f'<path d="{_d(part.path, scale)}" {fill}{line}/>'


def _family(name: str) -> str:
    """A font family for CSS: the name quoted, with a generic family after it."""
    safe = "".join(c for c in name if c.isalnum() or c in " -_")
    return f"&quot;{safe}&quot;, sans-serif"


def _frame(draw: ShapeDraw) -> tuple[float, float]:
    """The width and height of the shape's frame, before it is turned (its parts' paths)."""
    xs = [v for _, values in draw._path for v in values[0::2]]
    ys = [v for _, values in draw._path for v in values[1::2]]
    return (max(xs) - min(xs), max(ys) - min(ys)) if xs and ys else (0.0, 0.0)


def _reach(draw: ShapeDraw, scale: float) -> str:
    """A filter region in the frame's pixels wide enough for every blur and move of the shape."""
    width, height = _frame(draw)
    spread = max(
        (e.blur * 4 + math.hypot(getattr(e, "dx", 0.0), getattr(e, "dy", 0.0))
         for e in (draw.glow, draw.inner_shadow) if e is not None),
        default=0.0,
    ) + max((p.line.width for p in draw.parts if p.line is not None), default=0.0) + 2  # fmt: skip
    half_w, half_h = (width / 2 + spread) * scale, (height / 2 + spread) * scale
    return (
        f'filterUnits="userSpaceOnUse" x="{_px(-half_w)}" y="{_px(-half_h)}" '
        f'width="{_px(2 * half_w)}" height="{_px(2 * half_h)}"'
    )


def _reflection(
    draw: ShapeDraw, scale: float, ids: Callable[[], str], turn: str, reach: str
) -> str:
    """The shape's fill mirrored about its frame's bottom, ``gap`` below, blurred and faded."""
    found = draw.reflection
    assert found is not None
    width, height = _frame(draw)
    top = (height / 2 + found.gap) * scale
    fade, mask, blur = ids(), ids(), ids()
    stops = (
        f'<stop offset="0" stop-color="#fff" stop-opacity="{found.start_alpha:g}"/>'
        f'<stop offset="{found.end:g}" stop-color="#fff" stop-opacity="{found.end_alpha:g}"/>'
        f'<stop offset="{found.end:g}" stop-color="#fff" stop-opacity="0"/>'
    )
    span = height * scale
    room = (width / 2 + 4 * found.blur + 2) * scale
    mirror = f"matrix(1 0 0 -1 0 {_px(height * scale + found.gap * scale)})"
    blur_attr = ""
    defs = (
        f'<linearGradient id="{fade}" gradientUnits="userSpaceOnUse" x1="0" y1="{_px(top)}" '
        f'x2="0" y2="{_px(top + span)}">{stops}</linearGradient>'
        f'<mask id="{mask}" maskUnits="userSpaceOnUse" x="{_px(-room)}" '
        f'y="{_px(top - 4 * found.blur * scale)}" width="{_px(2 * room)}" '
        f'height="{_px(span + 8 * found.blur * scale)}">'
        f'<rect x="{_px(-room)}" y="{_px(top)}" width="{_px(2 * room)}" height="{_px(span)}" '
        f'fill="url(#{fade})"/></mask>'
    )
    if found.blur > 0:
        defs += (
            f'<filter id="{blur}" filterUnits="userSpaceOnUse" x="{_px(-room)}" '
            f'y="{_px(top - 4 * found.blur * scale)}" width="{_px(2 * room)}" '
            f'height="{_px(span + 8 * found.blur * scale)}">'
            f'<feGaussianBlur stdDeviation="{_px(found.blur * scale)}"/></filter>'
        )
        blur_attr = f' filter="url(#{blur})"'
    fill = _fill(draw._path, draw._fill, scale, ids, None)
    return (
        f'<svg class="sm-reflection" overflow="visible"><defs>{defs}{fill[0]}</defs>'
        f'<g transform="{turn}"><g mask="url(#{mask})"><g{blur_attr}><g transform="{mirror}">'
        f"{fill[1]}</g></g></g></g></svg>"
    )


def _fill(
    commands: tuple[PathCommand, ...],
    found: Paint | GradientDraw | None,
    scale: float,
    ids: Callable[[], str],
    over: Paint | None,
) -> tuple[str, str]:
    """A fill's definitions and its marks: a path in its paint, or in its gradient."""
    path = _d(commands, scale)
    if found is None:
        return "", ""
    if over is not None:
        return "", f'<path d="{path}" {_paint("fill", over)} stroke="none"/>'
    if isinstance(found, Paint):
        return "", f'<path d="{path}" {_paint("fill", found)} stroke="none"/>'
    return _gradient(found, path, scale, ids)


def _gradient(
    found: GradientDraw, path: str, scale: float, ids: Callable[[], str]
) -> tuple[str, str]:
    stops = "".join(
        f'<stop offset="{s.offset:.4g}" stop-color="#{s.paint.color}"'
        + (f' stop-opacity="{s.paint.alpha:g}"' if s.paint.alpha < 1 else "")
        + "/>"
        for s in found.stops
    )
    x1, y1, x2, y2 = (_px(v * scale) for v in (found.x1, found.y1, found.x2, found.y2))
    if found.kind == "linear":
        key = ids()
        return (
            f'<linearGradient id="{key}" gradientUnits="userSpaceOnUse" x1="{x1}" y1="{y1}" '
            f'x2="{x2}" y2="{y2}">{stops}</linearGradient>',
            f'<path d="{path}" fill="url(#{key})" stroke="none"/>',
        )
    if found.kind == "circle":
        key = ids()
        radius = _px(math.hypot(found.x2 - found.x1, found.y2 - found.y1) * scale)
        return (
            f'<radialGradient id="{key}" gradientUnits="userSpaceOnUse" cx="{x1}" cy="{y1}" '
            f'r="{radius}">{stops}</radialGradient>',
            f'<path d="{path}" fill="url(#{key})" stroke="none"/>',
        )
    # A rectangle's contours: four triangles from the focus to the box's sides, each a linear
    # gradient from the focus straight across to its side, inside the path.
    fx, fy = found.x1 * scale, found.y1 * scale
    hx, hy = found.x2 * scale, found.y2 * scale
    clip = ids()
    defs = [f'<clipPath id="{clip}"><path d="{path}"/></clipPath>']
    marks = []
    corners = [(-hx, -hy), (hx, -hy), (hx, hy), (-hx, hy)]
    ends = [(fx, -hy), (hx, fy), (fx, hy), (-hx, fy)]
    for k in range(4):
        key = ids()
        (ax, ay), (bx, by), (ex, ey) = corners[k], corners[(k + 1) % 4], ends[k]
        defs.append(
            f'<linearGradient id="{key}" gradientUnits="userSpaceOnUse" x1="{_px(fx)}" '
            f'y1="{_px(fy)}" x2="{_px(ex)}" y2="{_px(ey)}">{stops}</linearGradient>'
        )
        marks.append(
            f'<polygon points="{_px(fx)},{_px(fy)} {_px(ax)},{_px(ay)} {_px(bx)},{_px(by)}" '
            f'fill="url(#{key})"/>'
        )
    return "".join(defs), f'<g clip-path="url(#{clip})">{"".join(marks)}</g>'


def _inner(draw: ShapeDraw, scale: float, ids: Callable[[], str], reach: str) -> str:
    """The inner shadow: the outside moved by (-dx, -dy), blurred, kept inside the path.

    The outside is drawn as a rectangle well past the shape with the path cut out of it
    (``evenodd``), so that the blur has the outside to work on.
    """
    found = draw.inner_shadow
    if found is None:
        return ""
    clip, blur = ids(), ids()
    width, height = _frame(draw)
    room = (max(width, height) / 2 + 4 * found.blur + math.hypot(found.dx, found.dy) + 4) * scale
    path = _d(draw._path, scale)
    outside = f"M{_px(-room)} {_px(-room)} H{_px(room)} V{_px(room)} H{_px(-room)} Z {path}"
    filtered = ""
    defs = f'<clipPath id="{clip}"><path d="{path}"/></clipPath>'
    if found.blur > 0:
        defs += (
            f'<filter id="{blur}" {reach}><feGaussianBlur '
            f'stdDeviation="{_px(found.blur * scale)}"/></filter>'
        )
        filtered = f' filter="url(#{blur})"'
    return (
        f'<defs>{defs}</defs><g clip-path="url(#{clip})"><g{filtered} '
        f'opacity="{found.paint.alpha:g}"><path d="{outside}" fill-rule="evenodd" '
        f'fill="#{found.paint.color}" transform="translate({_px(-found.dx * scale)} '
        f'{_px(-found.dy * scale)})"/></g></g>'
    )


def _marks(
    draw: ShapeDraw,
    scale: float,
    ids: Callable[[], str],
    over: Paint | None = None,
    inner: str | None = None,
) -> str:
    """The shape's parts, back to front, each its fill, outline and ends; the inner shadow.

    Each in its paint, or all in ``over`` (a shadow's or a glow's silhouette); the inner shadow
    over the first part's fill, only with ``inner``, its filter region.
    """
    out = []
    for k, part in enumerate(draw.parts):
        defs, filled = _fill(part.path, part.fill, scale, ids, over)
        out += [f"<defs>{defs}</defs>" if defs else "", filled]
        if k == 0 and inner is not None and over is None:
            out.append(_inner(draw, scale, ids, inner))
        if part.line is not None:
            out.append(_stroke(part.path, part.line, scale, over))
    return "".join(out)


def _stroke(
    commands: tuple[PathCommand, ...], line: LineDraw, scale: float, over: Paint | None
) -> str:
    """A part's outline along its path, its dashes, and its arrowheads."""
    parts = []
    stroked, shapes = ends(commands, line)
    lined = _paint("stroke", over or line.paint)
    style = (
        f'stroke-width="{_px(line.width * scale)}" stroke-linecap="{_CAP[line.cap]}" '
        f'stroke-linejoin="{line.join}"'
    )
    if line.dash:
        style += f' stroke-dasharray="{" ".join(_px(d * scale) for d in line.dash)}"'
    parts.append(f'<path d="{_d(stroked, scale)}" fill="none" {lined} {style}/>')
    filled_end = _paint("fill", over or line.paint)
    for outline, values in shapes:
        points = " ".join(_px(v * scale) for v in values)
        if outline == "polygon":
            parts.append(f'<polygon points="{points}" {filled_end}/>')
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
                f'{_px(y * scale)})" {filled_end}/>'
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
    if draw.image is not None:
        return _uri(draw.image.media_type or "image/png", draw.image.data)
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
