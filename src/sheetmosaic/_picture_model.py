"""Pictures: the read model's types (``Sheet.pictures``), with xlio's names (§4.22)."""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field

import xlio


@dataclass(frozen=True, slots=True)
class Image:
    """A picture's image: its bytes as the file holds them.

    Attributes:
        media_type: The image part's content type (``image/png``), as the package states it.
        data: The image part's bytes.
        svg: An SVG version's bytes (``asvg:svgBlip``), which Excel draws in place of ``data``,
            or ``None``.
    """

    media_type: str | None
    data: bytes = field(repr=False)
    svg: bytes | None = field(default=None, repr=False)


@dataclass(frozen=True, slots=True)
class Picture:
    """A picture on the sheet (``xdr:pic``), in z-order, as the file states it.

    Its fields take xlio's names (``xlio.DrawingObject`` and ``xlio.Picture``); ``anchor`` is
    xlio's own ``Anchor``, in EMU as written. Where it lies on the page is the layout's
    (``RenderedSheet.pictures``).

    Attributes:
        anchor: Where it is anchored: kind, corners and size as written.
        name: ``cNvPr name``, or ``None``.
        description: The alternative text (``descr``), or ``None``.
        title: The title, or ``None``.
        hidden: Not drawn (``cNvPr hidden``).
        content_type: The embedded image's content type, or ``None`` without one.
        link_target: A linked image's target as written, never followed, or ``None``.
        link_external: The link's target mode is external.
        crop: Left, top, right and bottom crop as fractions of the image (negative: an outset),
            or ``None``.
        rotation: Clockwise rotation in degrees.
        flip_h: Mirrored horizontally.
        flip_v: Mirrored vertically.
        image: The image's bytes where they were read with the sheet (:func:`sheetmosaic.read`
            reads them before it closes the file); else ``None``, and
            :meth:`~sheetmosaic.Book.image` reads them while the book is open.
    """

    anchor: xlio.Anchor
    name: str | None = None
    description: str | None = None
    title: str | None = None
    hidden: bool = False
    content_type: str | None = None
    link_target: str | None = None
    link_external: bool = False
    crop: tuple[float, float, float, float] | None = None
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    image: Image | None = field(default=None, compare=False)
    _load: Callable[[], Image | None] | None = field(default=None, compare=False, repr=False)
    """Reads the image from the open book (``Book.image``)."""
    _lined: bool = field(default=False, compare=False, repr=False)
    """Whether the picture has an outline (``a:ln`` or a style's ``lnRef``), not drawn yet."""


@dataclass(frozen=True, slots=True)
class PictureDraw:
    """A picture placed on the page, for an output to draw (§4.22).

    Its box is resolved by the layout as Excel places it (captures ``picture_place`` and
    ``windows/picture_place``), in points from the rendered range's top-left corner; an output
    snaps it to its own pixels. What the box holds (the image, crop, rotation, flips) is the
    source ``picture``'s.

    Attributes:
        picture: The picture drawn.
        left: The left edge of the box its anchor gives.
        top: The box's top edge.
        width: The box's width; a rotated picture turns about the box's center.
        height: The box's height.
    """

    picture: Picture
    left: float
    top: float
    width: float
    height: float
