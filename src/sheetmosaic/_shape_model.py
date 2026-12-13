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
    _fill: str | None = field(default=None, compare=False, repr=False)
    """The solid fill drawn (``RRGGBB``), for a shape drawn so far (``_drawn``)."""
    _drawn: bool = field(default=False, compare=False, repr=False)
    """Whether the layout draws it so far: a rectangle of one solid fill or none, with no
    outline, text, effects or theme style (``_read_drawing.plain``); else it is reported."""
    _order: int = field(default=0, compare=False, repr=False)
    """Its place in the drawing's z-order, among pictures and shapes."""
    _groups: tuple[GroupLevel, ...] = field(default=(), compare=False, repr=False)
    """The groups it lies in, from the outermost (``GroupLevel``)."""
    _group_hidden: bool = field(default=False, compare=False, repr=False)
    """It lies in a hidden group."""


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
    """

    shape: Shape
    left: float
    top: float
    width: float
    height: float
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
