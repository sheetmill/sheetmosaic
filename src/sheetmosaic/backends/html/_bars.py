"""Data bars: a conditional format's bar, drawn as the cell's background image (§4.21).

The bar lies beneath the cell's text and over its fill, where ``_conditional_model.bar_box``
places it on the sheet's platform. A 2007 bar fades from its color to 85 % of the way to white
at its far end, as Excel's measured end colors show (captures ``cf_bars`` and
``windows/cf_bars``).
"""

from __future__ import annotations

from typing import TYPE_CHECKING

from sheetmosaic._conditional_model import BAR_UNIT, axis_box, bar_box
from sheetmosaic._fill_border_model import blend

if TYPE_CHECKING:
    from sheetmosaic._conditional_model import DataBarDraw
    from sheetmosaic._rendered import RenderedColumn, RenderedRow
    from sheetmosaic.backends.html._table import Page

FADE = 0.85
"""How far toward white a 2007 bar's far end is."""


Layer = tuple[str, float, float, float, float]
"""A background layer: its image, width, height, left and top, in points from the cell's top
left (its gridlines included)."""


def layers(page: Page, row: RenderedRow, column: RenderedColumn, bar: DataBarDraw) -> list[Layer]:
    """The background layers that draw ``bar``, the first on top: its axis, its fill, its border.

    A border is a unit wide inside the bar's box (captures ``cf_bars_ext`` and
    ``windows/cf_bars_ext``), drawn as the box in the border's color under the fill inset by a
    unit. The axis is dashed, three units on and one off: Excel draws about three quarters of it
    (the dash's own pattern is not captured).
    """
    width, height = column.width_pt or 0.0, row.height_pt or 0.0
    unit = BAR_UNIT.get(page.platform, BAR_UNIT["windows"])
    found: list[Layer] = []
    axis = axis_box(bar, width, height, page.platform)
    if axis is not None:
        on, off = _px(page, 3 * unit), _px(page, 4 * unit)
        color = f"#{bar.axis_color}"
        dash = f"repeating-linear-gradient({color},{color} {on},transparent {on} {off})"
        left, top, wide, tall = axis
        found.append((dash, wide, tall, left, top))
    box = bar_box(bar, width, height, page.platform)
    if box is None:
        return found
    left, top, wide, tall = box
    end = blend("FFFFFF", bar.color, FADE) if bar.gradient else bar.color
    fill = f"linear-gradient(to right,#{bar.color},#{end})"
    if bar.border is not None and wide > 2 * unit and tall > 2 * unit:
        found.append((fill, wide - 2 * unit, tall - 2 * unit, left + unit, top + unit))
        found.append((f"linear-gradient(#{bar.border},#{bar.border})", wide, tall, left, top))
    else:
        found.append((fill, wide, tall, left, top))
    return found


def _px(page: Page, points: float) -> str:
    return f"{points * 4 / 3 * page.zoom / 100:g}px"


def style(page: Page, layers: list[Layer]) -> list[str]:
    """The cell's style declarations that draw ``layers``, the first on top."""
    if not layers:
        return []

    def px(points: float) -> str:
        return _px(page, points)

    def each(values: list[str]) -> str:
        return ",".join(values)

    return [
        f"background-image:{each([image for image, *_ in layers])}",
        f"background-size:{each([f'{px(w)} {px(h)}' for _, w, h, _, _ in layers])}",
        f"background-position:{each([f'{px(x)} {px(y)}' for _, _, _, x, y in layers])}",
        "background-repeat:no-repeat",
        "background-origin:border-box",
    ]
