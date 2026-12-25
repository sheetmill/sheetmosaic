"""How a timeline is drawn: its built-in style's colors and its layout on each platform (§4.26).

Excel's built-in timeline styles are in no standard document: their colors are captured
(``timelines`` and ``windows/timelines``, the theme openpyxl writes), each from the style's
accent (``TimeSlicerStyleLight1`` and ``TimeSlicerStyleDark1`` take accent 1, and so on). The
layout is captured in Excel's own box (262.5 by 108 pt): the frame, the header's line, the strip
of periods with the selection shaded over the days it covers, the caption, the selection's
label and the level's name. Where Excel scrolls the strip to, the period labels, the level menu
and the clear-filter button are approximated and reported (``timeline.parts``).
"""

from __future__ import annotations

import colorsys
import datetime as dt
from dataclasses import dataclass

import xlformat

from sheetmosaic._model import Font
from sheetmosaic._platform import DEFAULT_REGIONAL_SETTINGS
from sheetmosaic._rendered import TextRun
from sheetmosaic._shape_draw import curve_stops
from sheetmosaic._shape_model import GradientDraw, Paint, PathCommand, PathDraw
from sheetmosaic._slicer_draw import border_color, color, solid_fill
from sheetmosaic._slicer_model import CustomStyle, Timeline, TimelineLevel
from sheetmosaic._table_model import DifferentialFormat

STYLES = {f"TimeSlicerStyle{tone}{k}": (tone == "Dark", k) for tone in ("Light", "Dark")
          for k in range(1, 7)}  # fmt: skip
"""Excel's built-in timeline styles: whether dark, and the accent each takes."""
DEFAULT = "TimeSlicerStyleLight1"


@dataclass(frozen=True)
class Geometry:
    """Where a platform draws a timeline's parts, in points from its box's top-left corner."""

    line: float
    """The frame's and the header line's width."""
    frame_mix: float
    """How far the frame's color goes from the accent toward white."""
    header_line: float
    """The header line's top."""
    strip: tuple[float, float]
    """The period strip's top and bottom."""
    left: float
    """The strip's left edge; it ends as far from the right."""


GEOMETRY = {
    "mac": Geometry(1.0, 0.25, 22.0, (75.0, 88.0), 6.0),
    "windows": Geometry(0.75, 0.0, 20.5, (72.25, 85.0), 6.25),
}
"""Each platform's layout, as captured (``timelines``)."""
PITCH: dict[TimelineLevel, float] = {"years": 40.0, "quarters": 25.83, "months": 33.67,
                                     "days": 22.67}  # fmt: skip
"""Points from one period's tile to the next, as captured at Excel's own width."""
SCROLL: dict[TimelineLevel, float] = {"years": 0.0, "quarters": 0.8, "months": 7.67, "days": 0.0}
"""Points the strip is scrolled past its first period, as Excel scrolls it at its own width
(approximated: Excel's rule is not known; days start at the selection's first day)."""
GAP = 1.0
"""The separator between two tiles."""
FONT = ("Calibri", 11.0)
LEVEL_NAMES = {"years": "YEARS", "quarters": "QUARTERS", "months": "MONTHS", "days": "DAYS"}


def _rect(x: float, y: float, w: float, h: float) -> tuple[PathCommand, ...]:
    return (("move", (x, y)), ("line", (x + w, y)), ("line", (x + w, y + h)),
            ("line", (x, y + h)), ("close", ()))  # fmt: skip


def _mix(rgb: str, white: float) -> str:
    channels = (int(rgb[k : k + 2], 16) for k in (0, 2, 4))
    return "".join(f"{round(c + (255 - c) * white):02X}" for c in channels)


def _darker(rgb: str, share: float) -> str:
    """``rgb`` at ``share`` of its HSL lightness (a dark style's selection, at its bottom)."""
    r, g, b = (int(rgb[k : k + 2], 16) / 255 for k in (0, 2, 4))
    h, lightness, s = colorsys.rgb_to_hls(r, g, b)
    out = colorsys.hls_to_rgb(h, lightness * share, s)
    return "".join(f"{round(c * 255):02X}" for c in out)


def _period(day: dt.date, level: TimelineLevel) -> tuple[dt.date, dt.date]:
    """The period ``day`` lies in: its first day and the next period's."""
    if level == "years":
        return dt.date(day.year, 1, 1), dt.date(day.year + 1, 1, 1)
    if level == "days":
        return day, day + dt.timedelta(days=1)
    months = 3 if level == "quarters" else 1
    first = (day.month - 1) // months * months + 1
    start = dt.date(day.year, first, 1)
    end_month = first + months
    end = dt.date(day.year + (end_month - 1) // 12, (end_month - 1) % 12 + 1, 1)
    return start, end


def _x(day: dt.date, origin: dt.date, level: TimelineLevel, pitch: float) -> float:
    """Points from the strip's first period to ``day``, through the period it lies in."""
    count, start = 0, origin
    while True:
        first, nxt = _period(start, level)
        if day < nxt or count > 4000:
            share = (day - first).days / max((nxt - first).days, 1)
            return count * pitch + share * (pitch - GAP)
        start, count = nxt, count + 1


def resolve(
    timeline: Timeline,
    left: float,
    top: float,
    width: float,
    height: float,
    platform: str,
    theme: tuple[str, ...],
    settings: xlformat.RegionalSettings = DEFAULT_REGIONAL_SETTINGS,
) -> tuple[tuple[PathDraw, ...], tuple[TextRun, ...], bool]:
    """A timeline's parts, its text, and whether a part of its style is not drawn.

    Its months are named as ``settings`` abbreviate them (``regional_objects``). Known deviation:
    the level's name is English, where Excel in Germany's region writes ``MONATE``, whatever its
    display language: the settings hold no such name (``timeline.parts`` reports the timeline).
    A style the workbook defines is drawn as :func:`_custom` says.
    """
    if timeline._custom is not None:
        return _custom(
            timeline, timeline._custom, left, top, width, height, platform, theme, settings
        )
    found = STYLES.get(timeline.style)
    fallback = False
    dark, accent_index = found or STYLES[DEFAULT]
    accent = color(f"accent{accent_index}", theme)
    geometry = GEOMETRY.get(platform, GEOMETRY["windows"])
    line = geometry.line
    frame = _mix(accent, geometry.frame_mix)
    parts = [PathDraw(_rect(0, 0, width, height), Paint(color("lt1", theme)), None)]
    for x, y, w, h in ((0, 0, width, line), (0, height - line, width, line),
                       (0, 0, line, height), (width - line, 0, line, height)):  # fmt: skip
        parts.append(PathDraw(_rect(x, y, w, h), Paint(frame), None))
    if timeline.show_header:
        parts.append(PathDraw(_rect(0, geometry.header_line, width, line), Paint(accent), None))
    level = timeline.level
    selection = timeline.selection
    top_strip, bottom = geometry.strip
    tiles = _tiles(timeline, width, geometry)
    text: list[TextRun] = []
    if tiles is not None:
        idle_tiles, chosen, gaps = tiles
        idle = color(f"lt1@{-0.25 if dark else -0.15}", theme)
        for a, b in idle_tiles:
            parts.append(PathDraw(_rect(a, top_strip, b - a, bottom - top_strip), Paint(idle),
                                  None))  # fmt: skip
        if chosen is not None:
            a, b = chosen
            upper = accent if dark else color(f"accent{accent_index}@0.6", theme)
            lower = _darker(accent, 0.53) if dark else _mix(accent, 0.03)
            shade = GradientDraw(
                "linear",
                curve_stops(Paint(upper), Paint(lower)),
                a, top_strip, a, bottom,
            )  # fmt: skip
            parts.append(PathDraw(_rect(a, top_strip, b - a, bottom - top_strip), shade, None))
            separator = color(f"accent{accent_index}@0.4", theme)
            parts.extend(PathDraw(_rect(x, top_strip, GAP, bottom - top_strip), Paint(separator),
                                  None) for x in gaps if a < x < b)  # fmt: skip
    font = Font(FONT[0], FONT[1])
    label = color(f"accent{accent_index}@-0.25", theme)
    if timeline.show_header:
        band = (left, top, width - 30.0, geometry.header_line)
        text.append(_run(timeline.caption, left + 4.0, top + 15.0, Font(FONT[0], FONT[1], True),
                         color("dk1", theme), band))  # fmt: skip
    if timeline.show_selection_label and selection is not None:
        text.append(_run(_label(selection, settings), left + 4.0, top + 40.0, font, label,
                         (left, top, width / 2, height)))  # fmt: skip
    if timeline.show_time_level:
        text.append(_run(LEVEL_NAMES[level], left + width - 75.0, top + 40.0, Font(FONT[0], 9.0),
                         "808080", (left + width / 2, top, width / 2, height)))  # fmt: skip
    return tuple(parts), tuple(text), fallback


def _tiles(
    timeline: Timeline, width: float, geometry: Geometry
) -> tuple[list[tuple[float, float]], tuple[float, float] | None, list[float]] | None:
    """Where the strip's period tiles lie across the timeline, as Excel draws them.

    Each tile's left and right edge, the selection's (its tiles and the gaps between them, not
    the gap after the last), and the left edge of each gap a tile leaves before the next, a
    ``GAP`` wide; ``None`` where the timeline has no periods to show.
    """
    level = timeline.level
    pitch = PITCH[level]
    right = width - geometry.left
    bounds = timeline.bounds
    selection = timeline.selection
    origin = None
    if level == "days" and selection is not None:
        origin = selection[0]
    elif bounds is not None:
        origin = _period(bounds[0], level)[0]
    if origin is None:
        return None
    start = geometry.left - SCROLL[level]
    end_x = start + _x(bounds[1], origin, level, pitch) if bounds is not None else right
    tiles, gaps = [], []
    x = start
    while x < min(right, end_x):
        a, b = max(x, geometry.left), min(x + pitch - GAP, right, end_x)
        if b > a:
            tiles.append((a, b))
        gaps.append(x + pitch - GAP)
        x += pitch
    chosen = None
    if selection is not None:
        sx = start + _x(selection[0], origin, level, pitch)
        ex = start + _x(selection[1] + dt.timedelta(days=1), origin, level, pitch) - GAP
        a, b = max(sx, geometry.left), min(ex, right)
        if b > a:
            chosen = (a, b)
    return tiles, chosen, gaps


ELEMENTS = {
    "wholeTable": ("fill", "border", "font"),
    "headerRow": ("fill", "border", "font"),
    "selectedTimeBlock": ("fill",),
    "unselectedTimeBlock": ("fill",),
    "selectedTimeBlockSpace": ("fill",),
    "selectionLabel": ("font",),
    "timeLevel": ("font",),
    "periodLabel1": ("font",),
    "periodLabel2": ("font",),
}
"""What each element of a custom timeline style may set without being reported: a solid fill,
a border, a font (its color, bold and italic). The whole's and the header's are drawn as
:func:`_custom` says; the blocks' fills and the selection label's and the level name's fonts as
captured on both platforms (``slicer_styles``' window ``timelines_saved``). The period labels'
text is not drawn (``timeline.parts``), so their fonts are not reported a second time."""


def _custom(
    timeline: Timeline,
    found: CustomStyle,
    left: float,
    top: float,
    width: float,
    height: float,
    platform: str,
    theme: tuple[str, ...],
    settings: xlformat.RegionalSettings,
) -> tuple[tuple[PathDraw, ...], tuple[TextRun, ...], bool]:
    """A timeline in a style the workbook defines, and whether a part of it is not drawn.

    As captured on both platforms (``slicer_styles``): the whole's fill is the background (where
    it has none the timeline is clear, the sheet's gridlines showing through it, unlike a
    slicer) and its border the frame (blended toward white as a built-in style's) and, unblended,
    the header's line; the header's font gives
    the caption's color and styles (regular where it says nothing); what is unset draws nothing
    of its own, the period blocks and the selection included, and the labels are in text 1. The
    timeline's own elements, as Excel saves them (``x15:dxfs``; window ``timelines_saved``):
    the selected blocks' fill, solid, the unselected blocks', the space after each selected
    block (the last one's too) in the selected blocks' space's fill, and the selection label's
    and the level name's font. What an element sets that is not drawn (``ELEMENTS``), and
    underlines, strikethrough, sizes and fills other than solid, are reported.
    """
    elements = dict(found)
    left_out = any(not _drawn_as(t, d) for t, d in elements.items())
    whole, header = elements.get("wholeTable"), elements.get("headerRow")
    geometry = GEOMETRY.get(platform, GEOMETRY["windows"])
    line = geometry.line
    background = solid_fill(whole)
    parts = [PathDraw(_rect(0, 0, width, height), Paint(background), None)] if background else []
    edge = border_color(whole)
    if edge is not None:
        frame = _mix(edge[0], geometry.frame_mix)
        for x, y, w, h in ((0, 0, width, line), (0, height - line, width, line),
                           (0, 0, line, height), (width - line, 0, line, height)):  # fmt: skip
            parts.append(PathDraw(_rect(x, y, w, h), Paint(frame), None))
        if timeline.show_header:
            parts.append(PathDraw(_rect(0, geometry.header_line, width, line), Paint(edge[0]),
                                  None))  # fmt: skip
    top_strip, bottom = geometry.strip
    tiles = _tiles(timeline, width, geometry)
    if tiles is not None:
        idle_tiles, chosen, gaps = tiles
        idle = solid_fill(elements.get("unselectedTimeBlock"))
        if idle is not None:
            for a, b in idle_tiles:
                parts.append(PathDraw(_rect(a, top_strip, b - a, bottom - top_strip),
                                      Paint(idle), None))  # fmt: skip
        picked = solid_fill(elements.get("selectedTimeBlock"))
        space = solid_fill(elements.get("selectedTimeBlockSpace"))
        if chosen is not None:
            a, b = chosen
            if picked is not None:
                parts.append(PathDraw(_rect(a, top_strip, b - a, bottom - top_strip),
                                      Paint(picked), None))  # fmt: skip
            if space is not None:  # each chosen tile's gap, the last one's too
                parts.extend(PathDraw(_rect(x, top_strip, GAP, bottom - top_strip), Paint(space),
                                      None) for x in gaps if a < x <= b + GAP / 2)  # fmt: skip
    text: list[TextRun] = []
    ink = color("dk1", theme)
    if timeline.show_header:
        caption = Font(FONT[0], FONT[1], bold=bool(header is not None and header.bold),
                       italic=bool(header is not None and header.italic))  # fmt: skip
        band = (left, top, width - 30.0, geometry.header_line)
        tint = header.color if header is not None and header.color else ink
        text.append(_run(timeline.caption, left + 4.0, top + 15.0, caption, tint, band))
    if timeline.show_selection_label and timeline.selection is not None:
        label = elements.get("selectionLabel")
        text.append(_run(_label(timeline.selection, settings), left + 4.0, top + 40.0,
                         _styled(Font(FONT[0], FONT[1]), label),
                         _ink(label, ink), (left, top, width / 2, height)))  # fmt: skip
    if timeline.show_time_level:
        half = (left + width / 2, top, width / 2, height)
        level = elements.get("timeLevel")
        text.append(_run(LEVEL_NAMES[timeline.level], left + width - 75.0, top + 40.0,
                         _styled(Font(FONT[0], 9.0), level), _ink(level, ink), half))  # fmt: skip
    return tuple(parts), tuple(text), left_out


def _drawn_as(element: str, found: DifferentialFormat) -> bool:
    """Whether every setting of a custom style's element is drawn (``ELEMENTS``)."""
    drawn = ELEMENTS.get(element)
    if drawn is None or found.underline or found.strike or found.size is not None:
        return False
    if found.fill is not None and ("fill" not in drawn or solid_fill(found) is None):
        return False
    if border_color(found) is not None and "border" not in drawn:
        return False
    has_font = found.color is not None or found.bold or found.italic
    return not has_font or "font" in drawn


def _styled(font: Font, found: DifferentialFormat | None) -> Font:
    if found is None:
        return font
    return Font(font.name, font.size, bold=bool(found.bold), italic=bool(found.italic))


def _ink(found: DifferentialFormat | None, ink: str) -> str:
    return found.color if found is not None and found.color else ink


def _label(selection: tuple[dt.date, dt.date], settings: xlformat.RegionalSettings) -> str:
    """The selection's label (approximated: the months' form at every level)."""
    first, last = selection
    months = settings.short_month_names
    assert months is not None
    a, b = months[first.month - 1], months[last.month - 1]
    if first.year == last.year:
        return f"{a} - {b} {last.year}" if a != b else f"{a} {last.year}"
    return f"{a} {first.year} - {b} {last.year}"


def _run(
    text: str, x: float, baseline: float, font: Font, color: str,
    clip: tuple[float, float, float, float],
) -> TextRun:  # fmt: skip
    return TextRun(text=text, x=x, y=baseline, width=0.0, clip=clip, align="left",
                   source=(0, 0), font=font, color=color)  # fmt: skip
