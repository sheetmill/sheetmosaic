"""Shapes: the read model's type (``Sheet.shapes``) and the layout's, with xlio's names (§4.22)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

import xlio

GroupLevel = tuple[tuple[float, float, float, float], float, bool, bool]
"""One group an object lies in, from the outermost: the object's (or the inner group's) frame as
fractions of the group's box (xlio's ``DrawingObject.frame``), and the group's rotation and
flips."""


@dataclass(frozen=True, slots=True)
class Shape:
    """A shape or connector on the sheet (``xdr:sp``, ``xdr:cxnSp``), as the file states it.

    In z-order among the sheet's shapes. Its fields take xlio's names (``xlio.DrawingObject``);
    ``anchor`` is xlio's own ``Anchor``, in EMU as written (a group's member carries its group's
    anchor). Where it lies on the page is the layout's (``RenderedSheet.shapes``).

    Attributes:
        anchor: Where it is anchored: kind, corners and size as written.
        kind: ``shape`` or ``connector``.
        geometry: The preset geometry's name (``prstGeom prst``: ``rect``, ``line``, ...), or
            ``None`` for a custom or missing one.
        name: ``cNvPr name``, or ``None``.
        description: The alternative text (``descr``), or ``None``.
        title: The title, or ``None``.
        hidden: Not drawn (``cNvPr hidden``); a member of a hidden group is not drawn either.
        rotation: Clockwise rotation in degrees, its own (``a:xfrm rot``).
        flip_h: Mirrored horizontally, its own.
        flip_v: Mirrored vertically, its own.
    """

    anchor: xlio.Anchor
    kind: Literal["shape", "connector"] = "shape"
    geometry: str | None = None
    name: str | None = None
    description: str | None = None
    title: str | None = None
    hidden: bool = False
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    _fill: xlio.DrawingFill | None = field(default=None, compare=False, repr=False)
    """The fill as xlio reads it (``spPr``'s), or ``None`` when the shape names none."""
    _outline: xlio.DrawingLine | None = field(default=None, compare=False, repr=False)
    """The outline as xlio reads it (``a:ln``), or ``None``."""
    _shadow: xlio.DrawingShadow | None = field(default=None, compare=False, repr=False)
    """The first outer shadow, as xlio reads it, or ``None``."""
    _effects: tuple[str, ...] = field(default=(), compare=False, repr=False)
    """Its effects by element name (xlio's), and ``scene3d`` and ``sp3d`` where it has them."""
    _adjustments: tuple[tuple[str, str | None], ...] = field(default=(), compare=False, repr=False)
    """The preset's adjustment guides as written (xlio's)."""
    _drawn: bool = field(default=False, compare=False, repr=False)
    """Whether the layout draws it (``_shape_draw.drawable``); else it is reported."""
    _order: int = field(default=0, compare=False, repr=False)
    """Its place in the drawing's z-order, among pictures and shapes."""
    _groups: tuple[GroupLevel, ...] = field(default=(), compare=False, repr=False)
    """The groups it lies in, from the outermost (``GroupLevel``)."""
    _group_hidden: bool = field(default=False, compare=False, repr=False)
    """It lies in a hidden group."""


PathCommand = tuple[Literal["move", "line", "cubic", "close"], tuple[float, ...]]
"""One step of a shape's outline (``ShapeDraw.path``): ``("move", (x, y))``, ``("line", (x, y))``,
``("cubic", (x1, y1, x2, y2, x, y))`` (a cubic Bézier through two control points) or
``("close", ())``."""

DashPattern = tuple[float, ...]


@dataclass(frozen=True, slots=True)
class Paint:
    """A color as drawn: ``RRGGBB`` and its opacity.

    Attributes:
        color: ``RRGGBB``.
        alpha: The opacity, from 0 (transparent) to 1 (opaque).
    """

    color: str
    alpha: float = 1.0


@dataclass(frozen=True, slots=True)
class LineEndDraw:
    """An arrowhead or other end of a line, as drawn (§4.22).

    Attributes:
        kind: ``triangle``, ``stealth``, ``diamond``, ``oval`` or ``arrow``.
        width: Its width across the line, in points.
        length: Its length along the line, in points.
    """

    kind: Literal["triangle", "stealth", "diamond", "oval", "arrow"]
    width: float
    length: float


@dataclass(frozen=True, slots=True)
class LineDraw:
    """A shape's outline, as drawn (§4.22).

    Attributes:
        width: Its width in points, as Excel draws it at zoom 100 on the sheet's platform: the
            file's width in whole device pixels of that platform (0.5 pt on the Mac, 0.75 on
            Windows), at least one, so the same file gives different widths on each.
        paint: Its color.
        dash: The lengths of its dashes and gaps in points, alternately, from a dash; empty
            for a solid line.
        cap: How its ends and its dashes' ends are drawn: ``flat``, ``round`` or ``square``.
        join: How its corners are drawn: ``round``, ``bevel`` or ``miter``.
        head: The end drawn at the path's start, or ``None``.
        tail: The end drawn at the path's finish, or ``None``.
    """

    width: float
    paint: Paint
    dash: DashPattern = ()
    cap: Literal["flat", "round", "square"] = "flat"
    join: Literal["round", "bevel", "miter"] = "round"
    head: LineEndDraw | None = None
    tail: LineEndDraw | None = None


@dataclass(frozen=True, slots=True)
class ShadowDraw:
    """A shape's outer shadow, as drawn (§4.22).

    The shape's fill and outline in one color, moved and blurred, under the shape.

    Attributes:
        dx: How far it is moved right, in points (left when negative).
        dy: How far it is moved down, in points.
        blur: The standard deviation of the Gaussian blur, in points, as Excel draws it on the
            sheet's platform (0.30 of the file's blur radius on the Mac, 0.42 on Windows), so an
            output blurs by it directly; 0 for none.
        paint: Its color.
    """

    dx: float
    dy: float
    blur: float
    paint: Paint


@dataclass(frozen=True, slots=True)
class ShapeDraw:
    """A shape placed on the page, for an output to draw (§4.22).

    Its box is resolved by the layout as Excel places it (captures ``drawing_layers`` and
    ``windows/drawing_layers``), in points from the rendered range's top-left corner, as a
    picture's is (``PictureDraw``): the box its anchor gives, in which the shape is turned and
    flipped as a picture's frame is.

    Attributes:
        shape: The shape drawn.
        left: The box's left edge.
        top: The box's top edge.
        width: The box's width.
        height: The box's height.
        rotation: The clockwise rotation drawn, in degrees: the shape's own, and its groups'.
        flip_h: Mirrored horizontally as drawn: its own flip and its groups'.
        flip_v: Mirrored vertically as drawn.
        path: Its outline, in points with the origin at the box's center, in its frame before
            it is flipped and turned: an output flips it, then turns it about the center, as
            ``flip_h``, ``flip_v`` and ``rotation`` say. The same on every platform.
        fill: The paint inside the path, or ``None``.
        line: The outline drawn along the path, or ``None``.
        shadow: Its outer shadow, or ``None``.
    """

    shape: Shape
    left: float
    top: float
    width: float
    height: float
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    path: tuple[PathCommand, ...] = ()
    fill: Paint | None = None
    line: LineDraw | None = None
    shadow: ShadowDraw | None = None
