"""Pictures: the read model's types (``Sheet.pictures``), with xlio's names (§4.22)."""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field

import xlio

_GroupLevel = tuple[tuple[float, float, float, float], float, bool, bool, float]
"""As ``_shape_model.GroupLevel`` (a model module imports no other)."""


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
class ConvertiblePicture:
    """An image a browser does not draw, as a ``picture_converter`` receives it.

    Attributes:
        data: The image part's bytes.
        media_type: Its content type as the package states it (``image/x-emf``,
            ``image/x-wmf``, ``image/tiff``), as ``Image.media_type`` says it.
        width: The largest width in points the image part is drawn at on the first sheet that
            asks for it: the converter is called once an image part a book, so a part another
            sheet draws larger is drawn from this one (a converter that returns SVG scales
            without loss).
        height: The largest height in points it is drawn at there, with ``width``.
        part: The image part's name in the package (``xl/media/image1.emf``), or ``None``.
    """

    data: bytes = field(repr=False)
    media_type: str
    width: float
    height: float
    part: str | None = None


PictureConverter = Callable[[ConvertiblePicture], Image | None]
"""A caller's converter: the image to draw (PNG, JPEG, GIF, BMP or SVG), or ``None``."""


class Conversions:
    """A book's converter and what it gave, an image part once (``Sheet._conversions``)."""

    __slots__ = ("converter", "done", "unwrapped")

    def __init__(self, converter: PictureConverter | None) -> None:
        self.converter = converter
        self.done: dict[object, tuple[Image | None, str]] = {}
        """An image part's converted image and where it comes from (``PictureDraw._source``)."""
        self.unwrapped: dict[object, tuple[Image, tuple[float, float, float, float]] | None] = {}
        """An image part's unwrapped bitmap and its place in the frame, or ``None``."""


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
    _order: int = field(default=0, compare=False, repr=False)
    """Its place in the drawing's z-order, among pictures and shapes."""
    _groups: tuple[_GroupLevel, ...] = field(default=(), compare=False, repr=False)
    """The groups it lies in, from the outermost (``_shape_model.GroupLevel``)."""
    _group_hidden: bool = field(default=False, compare=False, repr=False)
    """It lies in a hidden group."""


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
        rotation: The clockwise rotation drawn, in degrees: the picture's own, and for a member
            of a group, its groups' too.
        flip_h: Mirrored horizontally as drawn: its own flip and its groups'.
        flip_v: Mirrored vertically as drawn.
        image: The image drawn in place of the picture's own, or ``None`` to draw its own:
            the bitmap an EMF wraps, unwrapped by the layout, or what the caller's
            ``picture_converter`` gave for an image a browser does not draw.
        crop: The crop drawn (as ``Picture.crop``): the picture's own, or for an
            unwrapped bitmap the crop that draws it where the metafile draws it in its frame;
            ``None`` for none.
    """

    picture: Picture
    left: float
    top: float
    width: float
    height: float
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    image: Image | None = field(default=None, compare=False, repr=False)
    crop: tuple[float, float, float, float] | None = None
    _source: str = field(default="own", compare=False, repr=False)
    """Where ``image`` comes from: ``own`` (none), ``unwrapped`` (``_metafile``), ``converted``
    (the caller's converter), or ``refused`` (the converter failed: none)."""
