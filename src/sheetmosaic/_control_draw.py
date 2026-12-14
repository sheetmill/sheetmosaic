"""A form control's look as Excel draws it on each platform (§4.25): its parts and its text.

Measured on the captures ``controls`` (Excel for Mac) and ``windows/controls``. A control is
drawn in control pixels, the unit of a VML anchor's offsets: 1 pt on the Mac and 0.75 on
Windows; most of a control has the same count of them on both platforms (a button's shadow is
two, a check box's square thirteen, set five in), the Mac drawing flat black squares and rings
where Windows draws sunken ones, and Windows a scroll bar as a flat track and a thumb where the
Mac draws arrows and a dotted track. Every part is a filled rectangle, triangle or ellipse, an
edge a rectangle one control pixel wide, so that an output draws and never derives.
"""

from __future__ import annotations

import math

import xlformat

from sheetmosaic._control_model import Control, ControlPart
from sheetmosaic._model import Font
from sheetmosaic._platform import text_width
from sheetmosaic._rendered import TextRun
from sheetmosaic._shape_model import Paint, PathCommand

PIXEL = {"mac": 1.0, "windows": 0.75}
"""Points in a control pixel, as in a VML anchor's offsets (``_pass_notes.ANCHOR_PIXEL``)."""

FACE, LIGHT, SHADE, DARK, BLACK, WHITE = "F0F0F0", "FFFFFF", "A0A0A0", "646464", "000000", "FFFFFF"
"""The colors controls are drawn in, as captured (``controls``): the system's face, highlight,
shadow and dark shadow, black and white."""
THUMB = "858585"
"""A Windows scroll bar's thumb."""
DOTS = "A9A9A9"
"""The Mac's dotted scroll track, its pattern of black and light gray drawn as its mean."""
SQUARE = 13
"""A check box's square, in control pixels, set ``INSET`` in from its box's left edge."""
INSET = 5
RING = 12
"""An option button's ring, in control pixels."""
CAPTION = 22
"""Where a check box's or option button's caption starts, in control pixels from its left edge."""
ARROWS = 16
"""A drop-down's arrow button and a list box's or scroll bar's track, in control pixels across."""
LIST_TRACK = {"mac": 16, "windows": 22}
"""A list box's scroll track, in control pixels across: on Windows 22 for a list of VML only
(whatever its VML ``Dx``), its properties part's ``dx`` and a pixel where it has one."""
LIST_LINES = {"mac": ("Helvetica", 13.0, 13.5, "AAD0B9", 2), "windows": ("Tahoma", 8.0, 8.5,
                                                                          "0078D4", 4)}  # fmt: skip
"""A list box's lines: font, size, the baseline's depth below a line's top in points, the
selected line's color, and where the text starts, in control pixels from the box's left edge
(a pixel further in a 3-D frame). The lines share the box's height less a control pixel
equally, one a ``Page`` (captured, ``controls``' windows ``items`` and ``items_more``)."""
HIGHLIGHT_TEXT = {"mac": None, "windows": WHITE}
"""A selected line's text color (``None``: black)."""
ITEM_FONT = {"mac": ("Helvetica", 12.0), "windows": ("Tahoma", 8.0)}
"""The font a drop-down shows its item in (approximated: the captures show a small sans serif on
Windows and a larger one on the Mac)."""
CAPTION_FONT = ("Calibri", 11.0)
"""A caption's font where its text box names none."""


def _rect(x: float, y: float, w: float, h: float) -> tuple[PathCommand, ...]:
    return (("move", (x, y)), ("line", (x + w, y)), ("line", (x + w, y + h)),
            ("line", (x, y + h)), ("close", ()))  # fmt: skip


def _ellipse(cx: float, cy: float, rx: float, ry: float) -> tuple[PathCommand, ...]:
    k = 0.5522847498307936
    return (
        ("move", (cx + rx, cy)),
        ("cubic", (cx + rx, cy + ry * k, cx + rx * k, cy + ry, cx, cy + ry)),
        ("cubic", (cx - rx * k, cy + ry, cx - rx, cy + ry * k, cx - rx, cy)),
        ("cubic", (cx - rx, cy - ry * k, cx - rx * k, cy - ry, cx, cy - ry)),
        ("cubic", (cx + rx * k, cy - ry, cx + rx, cy - ry * k, cx + rx, cy)),
        ("close", ()),
    )


def _triangle(cx: float, cy: float, w: float, h: float, pointing: str) -> tuple[PathCommand, ...]:
    if pointing in ("up", "down"):
        tip, base = (cy - h / 2, cy + h / 2) if pointing == "up" else (cy + h / 2, cy - h / 2)
        return (("move", (cx - w / 2, base)), ("line", (cx + w / 2, base)), ("line", (cx, tip)),
                ("close", ()))  # fmt: skip
    tip, base = (cx - h / 2, cx + h / 2) if pointing == "left" else (cx + h / 2, cx - h / 2)
    return (("move", (base, cy - w / 2)), ("line", (base, cy + w / 2)), ("line", (tip, cy)),
            ("close", ()))  # fmt: skip


def _solid(path: tuple[PathCommand, ...], color: str, alpha: float = 1.0) -> ControlPart:
    return ControlPart(path, Paint(color, alpha), None)


class _Pen:
    """Parts in control pixels, snapped to them, within a box of ``w`` by ``h`` points."""

    def __init__(self, unit: float, w: float, h: float) -> None:
        self.u, self.w, self.h = unit, w, h
        self.parts: list[ControlPart] = []

    def box(self, x: float, y: float, w: float, h: float, color: str) -> None:
        if w > 0 and h > 0:
            self.parts.append(_solid(_rect(x, y, w, h), color))

    def raised(
        self, x: float, y: float, w: float, h: float, light: bool = False, dark: str = DARK
    ) -> None:
        """A button's face: its shadow two control pixels on the right and bottom.

        A button's outer shadow is dark gray; an arrow button's (a drop-down's, a spinner's)
        black, a drop-down's with a highlight on its top and left (captured, ``controls``).
        """
        u = self.u
        self.box(x, y, w, h, FACE)
        if light:
            self.box(x, y, w - u, u, LIGHT)
            self.box(x, y, u, h - u, LIGHT)
        self.box(x + w - 2 * u, y, u, h - u, SHADE)
        self.box(x, y + h - 2 * u, w - u, u, SHADE)
        self.box(x + w - u, y, u, h, dark)
        self.box(x, y + h - u, w, u, dark)

    def sunken(self, x: float, y: float, w: float, h: float) -> None:
        """A field's edge: shadow then dark shadow on its top and left, face on the others."""
        u = self.u
        self.box(x, y, w, u, SHADE)
        self.box(x, y, u, h, SHADE)
        self.box(x + u, y + u, w - 2 * u, u, DARK)
        self.box(x + u, y + u, u, h - 2 * u, DARK)
        self.box(x + w - u, y + u, u, h - u, FACE)
        self.box(x + u, y + h - u, w - u, u, FACE)

    def frame(self, x: float, y: float, w: float, h: float, color: str) -> None:
        """A rectangle's edge, one control pixel wide, inside it."""
        u = self.u
        self.box(x, y, w, u, color)
        self.box(x, y + h - u, w, u, color)
        self.box(x, y, u, h, color)
        self.box(x + w - u, y, u, h, color)


def resolve(
    control: Control, left: float, top: float, w: float, h: float, platform: str
) -> tuple[tuple[ControlPart, ...], tuple[TextRun, ...]]:
    """A control's parts, in points from its box's corner, and its text, in sheet points."""
    u = PIXEL.get(platform, 0.75)
    pen = _Pen(u, w, h)
    mac = platform == "mac"
    kind = control.kind
    text: list[TextRun] = []
    if kind == "button":
        pen.raised(0, 0, w, h)
        text += _caption(control, left, top, w, h, "center", u)
    elif kind in ("check_box", "option_button"):
        size = (SQUARE if kind == "check_box" else RING) * u
        x0, y0 = INSET * u, _snap((h - size) / 2, u)
        if kind == "check_box":
            _check(pen, control, x0, y0, size, mac)
        else:
            _radio(pen, control, x0, y0, size, mac)
        text += _caption(control, left + CAPTION * u, top, w - CAPTION * u, h, "left", u)
    elif kind == "drop_down":
        pen.box(0, 0, w, h, WHITE)
        pen.sunken(0, 0, w, h)
        bw = min(max(h - 4 * u, 0.0), w - 4 * u)  # as wide as the field is tall
        bx = w - 2 * u - bw
        pen.raised(bx, 2 * u, bw, h - 3 * u, light=True, dark=BLACK)
        pen.parts.append(_solid(_triangle(bx + bw / 2, h / 2, 7 * u, 4 * u, "down"), BLACK))
        chosen = _chosen(control)
        if chosen:
            name, size = ITEM_FONT.get(platform, ITEM_FONT["windows"])
            text.append(_run(chosen, left + 6 * u, top, h, Font(name, size), None,
                             (left, top, left + bx, top + h)))  # fmt: skip
    elif kind == "list_box":
        pen.box(0, 0, w, h, WHITE)
        if control._flat:
            pen.frame(0, 0, w, h, BLACK)
            edge = u
        else:
            pen.box(0, 0, w, u, SHADE)
            pen.box(0, 0, u, h, SHADE)
            pen.box(u, u, w - u, u, DARK)
            pen.box(u, u, u, h - u, DARK)
            edge = 2 * u
        track = LIST_TRACK[platform if platform in LIST_TRACK else "windows"]
        if not mac and control._dx is not None and 0 < control._dx < 1000:
            track = control._dx + 1  # a properties part's width, and a pixel
        across = track * u
        if control._flat and not mac:  # inside the frame, a control pixel narrower
            across -= u
            fits = control._page is not None and len(control.items) <= control._page
            if fits and not mac:  # nothing to scroll: the track set in a pixel each side
                _track(pen, w - across, u, across - 2 * u, h - 2 * u, 0.0, mac, vertical=True)
            else:
                _track(pen, w - u - across, u, across, h - 2 * u, 0.0, mac, vertical=True)
            right = w - u - across - u
        else:  # on the Mac under a flat frame, from the frame's inner edge
            y = u if control._flat else 2 * u
            _track(pen, w - across, y, across, h - y, 0.0, mac, vertical=True)
            right = w - across - u
        text += _lines(pen, control, left, top, edge, right, platform)
    elif kind == "spinner":
        half = h / 2
        pen.raised(0, 0, w, half, dark=BLACK)
        pen.raised(0, half, w, h - half, dark=BLACK)
        tw = max(min(w * 0.45, half), u)
        pen.parts.append(_solid(_triangle(w / 2, half / 2, tw, tw / 2, "up"), BLACK))
        pen.parts.append(_solid(_triangle(w / 2, half + half / 2, tw, tw / 2, "down"), BLACK))
    elif kind == "scroll_bar":
        share = _share(control)
        _track(pen, 0, 0, w, h, share, mac, vertical=not control._horizontal)
    elif kind == "group_box":
        caption = _caption(control, left + 8 * u, top - 1.5 * u, w - 16 * u, 12 * u, "left", u)
        pen.frame(0, 0, w, h, SHADE)  # its top edge on the box's, under the caption
        for run in caption:
            pen.box(run.x - left - u, 0, run.width + 2 * u, u, WHITE)
        text += caption
    elif kind == "label":
        text += _caption(control, left + 3 * u, top, w - 3 * u, 0.0, "left", u)
    return tuple(p for p in pen.parts if not _empty(p)), tuple(text)


def _lines(
    pen: _Pen, control: Control, left: float, top: float, edge: float, right: float,
    platform: str,
) -> list[TextRun]:  # fmt: skip
    """A list box's lines from its first shown, the selected ones highlighted.

    None where its ``Page`` is none or 0 (captured on both platforms, ``controls``).
    """
    page = control._page
    if not page or page <= 0 or not control.items:
        return []
    u, h = pen.u, pen.h
    name, size, depth, color, inset = LIST_LINES.get(platform, LIST_LINES["windows"])
    pitch = (h - u) / page
    found = []
    for k, item in enumerate(control.items[control._top : control._top + page]):
        y = u + k * pitch
        if y >= h:
            break
        chosen = control._top + k + 1 in control.selected
        if chosen:
            y0, y1 = _snap(y, u), min(_snap(y + pitch, u), h - edge)
            pen.box(edge, y0, right - edge, y1 - y0, color)
        x = left + (inset + (edge > u)) * u
        found.append(_run(item, x, top + y + depth, 0.0, Font(name, size),
                          HIGHLIGHT_TEXT.get(platform) if chosen else None,
                          (left + edge, top + edge, left + right, top + h - edge)))  # fmt: skip
    return found


def _empty(part: ControlPart) -> bool:
    xs = [v for _, a in part.path for v in a[0::2]]
    ys = [v for _, a in part.path for v in a[1::2]]
    return not xs or max(xs) - min(xs) <= 0 or max(ys) - min(ys) <= 0


def _snap(value: float, unit: float) -> float:
    return math.floor(value / unit + 0.5) * unit if unit > 0 else value


def _check(pen: _Pen, control: Control, x: float, y: float, size: float, mac: bool) -> None:
    u = pen.u
    flat = mac or control._flat
    mixed = control.checked == "mixed"
    pen.box(x, y, size, size, "808080" if mixed and mac else WHITE)
    if mixed and not mac:
        pen.parts.append(_solid(_rect(x + 2 * u, y + 2 * u, size - 4 * u, size - 4 * u),
                                "808080", 0.5))  # fmt: skip
    if flat:
        pen.frame(x, y, size, size, BLACK)
    else:
        pen.sunken(x, y, size, size)
    if control.checked in ("checked", "mixed") and not (mixed and mac):
        # the check mark: a short stroke down and a long one up, three control pixels thick
        s = u
        corners = ((3, 5), (5, 7), (9, 3), (9, 6), (5, 10), (3, 8))
        mark: tuple[PathCommand, ...] = (
            ("move", (x + corners[0][0] * s, y + corners[0][1] * s)),
            *(("line", (x + cx * s, y + cy * s)) for cx, cy in corners[1:]),
            ("close", ()),
        )
        pen.parts.append(_solid(mark, BLACK))


def _radio(pen: _Pen, control: Control, x: float, y: float, size: float, mac: bool) -> None:
    u = pen.u
    r = size / 2
    cx, cy = x + r, y + r
    pen.parts.append(_solid(_ellipse(cx, cy, r, r), BLACK if mac or control._flat else SHADE))
    pen.parts.append(_solid(_ellipse(cx, cy, r - u, r - u), WHITE))
    if control.checked == "checked":
        dot = 3 * u
        pen.parts.append(_solid(_ellipse(cx, cy, dot, dot), BLACK))


def _share(control: Control) -> float:
    """Where a scroll bar's value lies between its minimum and maximum, 0 to 1."""
    low = control.minimum if control.minimum is not None else 0
    high = control.maximum if control.maximum is not None else 100
    value = control.value if control.value is not None else low
    if high <= low:
        return 0.0
    return max(0.0, min((value - low) / (high - low), 1.0))


def _track(
    pen: _Pen, x: float, y: float, w: float, h: float, share: float, mac: bool, vertical: bool
) -> None:
    """A scroll bar's track and thumb.

    On the Mac arrows at both ends, a dotted track and a face for the thumb; on Windows a flat
    track and a gray thumb.
    """
    u = pen.u
    if w <= 0 or h <= 0:
        return
    across, along = (w, h) if vertical else (h, w)

    def place(a: float, b: float, length: float, breadth: float) -> tuple[float, float, float,
                                                                          float]:  # fmt: skip
        return (x + b, y + a, breadth, length) if vertical else (x + a, y + b, length, breadth)

    if not mac:
        pen.box(x, y, w, h, FACE)
        thumb = min(8 * u, along)
        at = _snap(share * (along - thumb - 16 * u) + 8 * u, u) if along > thumb + 16 * u else 0
        tx, ty, tw, th = place(at, across / 2 - 3 * u, thumb, 6 * u)
        pen.box(tx, ty, tw, th, THUMB)
        return
    end = min(across, along / 3)
    for a, pointing in ((0.0, "up" if vertical else "left"),
                        (along - end, "down" if vertical else "right")):  # fmt: skip
        bx, by, bw, bh = place(a, 0, end, across)
        pen.raised(bx, by, bw, bh, dark=BLACK)
        pen.parts.append(_solid(_triangle(bx + bw / 2, by + bh / 2, end * 0.5, end * 0.3,
                                          pointing), BLACK))  # fmt: skip
    room = along - 2 * end
    if room <= 0:
        return
    tx, ty, tw, th = place(end, 0, room, across)
    pen.box(tx, ty, tw, th, DOTS)
    thumb = min(end, room)
    tx, ty, tw, th = place(end + share * (room - thumb), 0, thumb, across)
    pen.raised(tx, ty, tw, th, dark=BLACK)


def _chosen(control: Control) -> str:
    if not control.selected:
        return ""
    k = control.selected[0]
    return control.items[k - 1] if 1 <= k <= len(control.items) else ""


def _caption(
    control: Control, left: float, top: float, w: float, h: float, align: str, u: float
) -> list[TextRun]:
    """A caption's runs on one line: centered in the box (``h`` > 0) or from its top."""
    if not control.text:
        return []
    runs = control._runs or ((control.text, None, None, None, False, False),)
    pieces = []
    for text, face, size, color, bold, italic in runs:
        text = text.replace("\n", " ")
        if not text:
            continue
        name, default = CAPTION_FONT
        font = Font(face or name, size if size and 1 <= size <= 409 else default, bold, italic)
        pieces.append((text, font, color))
    if not pieces:
        return []
    widths = [_width(t, f) for t, f, _ in pieces]
    total = sum(widths)
    tallest = max(f.size for _, f, _ in pieces)
    x = left + max((w - total) / 2, 0.0) if align == "center" else left
    baseline = top + (h + tallest * 0.7) / 2 if h > 0 else top + 3 * u + tallest * 0.8
    clip = (left, top, left + max(w, total), top + max(h, tallest * 1.5))
    out = []
    for (text, font, color), width in zip(pieces, widths, strict=True):
        out.append(_run(text, x, baseline, 0.0, font, color, clip, width))
        x += width
    return out


def _run(
    text: str,
    x: float,
    top: float,
    h: float,
    font: Font,
    color: str | None,
    clip: tuple[float, float, float, float],
    width: float | None = None,
) -> TextRun:
    """A run at ``x``; its baseline ``top`` when ``h`` is 0, else centered in ``h`` from it."""
    baseline = top if h == 0 else top + (h + font.size * 0.7) / 2
    return TextRun(
        text=text,
        x=x,
        y=baseline,
        width=width if width is not None else _width(text, font),
        clip=clip,
        align="left",
        source=(0, 0),
        font=font,
        color=color,
    )


def _width(text: str, font: Font) -> float:
    """The run's width; a face xlformat has not measured is taken at Calibri's widths.

    The width only centers a caption.
    """
    try:
        spec = xlformat.Font(font.name, font.size, font.bold, font.italic)
        return float(text_width(text, spec))
    except LookupError:
        return float(text_width(text, xlformat.Font("Calibri", font.size, font.bold, font.italic)))
