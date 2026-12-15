"""Shapes: the read model's type (``Sheet.shapes``) and the layout's, with xlio's names (§4.22)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Literal

import xlio

if TYPE_CHECKING:
    from sheetmosaic._model import Font
    from sheetmosaic._rendered import TextRun

GroupLevel = tuple[tuple[float, float, float, float], float, bool, bool, float]
"""One group an object lies in, from the outermost: the object's (or the inner group's) frame as
fractions of the group's box (xlio's ``DrawingObject.frame``), the group's rotation and flips,
and its child space's width over its height (``chExt``; 1 where it has none)."""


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
        text: Its text (``xdr:txBody``), paragraphs joined by line feeds and a line break within
            a paragraph a line feed too, or ``None`` when it has none; whether or not the
            layout draws it.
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
    text: str | None = None
    _fill: xlio.DrawingFill | None = field(default=None, compare=False, repr=False)
    """The fill as xlio reads it (``spPr``'s), or ``None`` when the shape names none."""
    _outline: xlio.DrawingLine | None = field(default=None, compare=False, repr=False)
    """The outline as xlio reads it (``a:ln``), or ``None``."""
    _shadow: xlio.DrawingShadow | None = field(default=None, compare=False, repr=False)
    """The first outer shadow, as xlio reads it, or ``None``."""
    _effects: tuple[str, ...] = field(default=(), compare=False, repr=False)
    """Its effects by element name (xlio's), and ``scene3d`` and ``sp3d`` where it has them."""
    _effect_list: tuple[tuple[str, tuple[tuple[str, str], ...], xlio.DrawingColor | None], ...] = (
        field(default=(), compare=False, repr=False)
    )
    """Each effect's element name, attributes and color as written (``a:effectLst``)."""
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
    _body: ShapeBody | None = field(default=None, compare=False, repr=False)
    """Its text as the layout draws it, fonts and colors resolved, or ``None`` without text."""
    _custom: Any = field(default=None, compare=False, repr=False)
    """Its own geometry (``a:custGeom``) in a preset's form (``_preset_geometry.custom``), or
    ``None``: drawn in place of ``geometry``."""
    _diagram: tuple[float, float, float, float] | None = field(
        default=None, compare=False, repr=False
    )
    """For a shape of a SmartArt diagram's saved drawing: its box (left, top, width, height) in
    points from the diagram frame's top left; ``None`` for any other shape."""
    _drawing_extent: tuple[float, float, float, float] | None = field(
        default=None, compare=False, repr=False
    )
    """For a diagram's shape, the extent of its whole saved drawing (left, top, right, bottom), as
    ``_diagram`` gives a box: the layout centers the drawing in the frame."""
    _text_box: tuple[float, float, float, float] | None = field(
        default=None, compare=False, repr=False
    )
    """For a diagram's shape, its text's box (``dsp:txXfrm``) as ``_diagram`` gives its box, or
    ``None``: its text is laid out there, not in the shape's box."""


@dataclass(frozen=True, slots=True)
class ShapeTextPiece:
    """A run of a shape's paragraph, its font resolved (private to the layout).

    Attributes:
        text: Its text; a line break within the paragraph (``a:br``) is a line feed.
        font: Its font: face, size, styles and color as drawn.
        kerning: The size in points from which its pairs are kerned (``kern``), or ``None``.
    """

    text: str
    font: Font
    kerning: float | None = None


@dataclass(frozen=True, slots=True)
class ShapeParagraph:
    """A paragraph of a shape's text (private to the layout).

    Attributes:
        pieces: Its runs in order; empty for an empty paragraph.
        end: The font that sizes it when it has no text (``a:endParaRPr``, else the defaults).
        align: ``l``, ``ctr``, ``r``, ``just`` or ``dist`` as stored.
        before: Space before it: points, or a fraction of its first line (``spcPct``).
        after: Space after it, the same.
        spacing: Its line spacing: a fraction of the font's (``spcPct``) or points, or ``None``.
    """

    pieces: tuple[ShapeTextPiece, ...]
    end: Font
    align: str = "l"
    before: tuple[float, bool] = (0.0, True)
    after: tuple[float, bool] = (0.0, True)
    spacing: tuple[float, bool] | None = None


@dataclass(frozen=True, slots=True)
class ShapeBody:
    """A shape's text body as the layout draws it (private): insets in points, the rest stored.

    Attributes:
        paragraphs: Its paragraphs.
        insets: Left, top, right and bottom insets in points.
        anchor: ``t``, ``ctr``, ``b`` (``just`` and ``dist`` as ``ctr``).
        wrap: Lines wrap at the text box's width (``wrap="square"``, the default).
        vertical: ``horz``, ``vert``, ``vert270`` or another value as stored.
        clip_x: Text past the box's sides is cut (``horzOverflow="clip"``).
        clip_y: Text past its top and bottom is cut (``vertOverflow="clip"``).
        font_scale: ``normAutofit``'s font scale, 1 without one.
        spacing_reduction: ``normAutofit``'s line spacing reduction, 0 without one.
        rotation: The text's own rotation in degrees (``bodyPr rot``).
        upright: ``upright``: the text stays level when the shape turns.
    """

    paragraphs: tuple[ShapeParagraph, ...]
    insets: tuple[float, float, float, float] = (7.2, 3.6, 7.2, 3.6)
    anchor: str = "t"
    wrap: bool = True
    vertical: str = "horz"
    clip_x: bool = False
    clip_y: bool = False
    font_scale: float = 1.0
    spacing_reduction: float = 0.0
    rotation: float = 0.0
    upright: bool = False


@dataclass(frozen=True, slots=True)
class ShapeTextLine:
    """One line of a shape's text as Excel draws it (§4.22).

    Attributes:
        x: The left edge of its first glyph's advance, in the text's frame
            (``ShapeTextDraw``).
        baseline: Its baseline, in the same frame.
        runs: Its runs left to right, each with its font, color and width; their ``x`` and ``y``
            and ``clip`` are in the same frame, ``clip`` the text box when its text is cut, else
            a box as large as the text.
    """

    x: float
    baseline: float
    runs: tuple[TextRun, ...]


@dataclass(frozen=True, slots=True)
class ShapeTextDraw:
    """A shape's text as Excel lays it out (§4.22), for an output to draw.

    In the text's frame: points from the shape's box's center, before the text is turned. An
    output turns the text by ``rotation`` about the box's center, then with the shape
    (``ShapeDraw.rotation``); the shape's flips do not mirror its text.

    Attributes:
        left: The text box's left edge: the shape's box less its insets.
        top: Its top edge.
        width: Its width: what the lines wrap to.
        height: Its height.
        rotation: Degrees clockwise the text is turned about the box's center: 90 for vertical
            text (``vert``), 270 for ``vert270``, with the text's own rotation; 0 for most.
        clip: Text past the text box is cut (each run's ``clip`` is that box); else it spills
            out.
        lines: Its lines, top to bottom.
    """

    left: float
    top: float
    width: float
    height: float
    rotation: float = 0.0
    clip: bool = False
    lines: tuple[ShapeTextLine, ...] = ()


PathCommand = tuple[Literal["move", "line", "cubic", "close"], tuple[float, ...]]
"""One step of a path (``PathDraw.path``): ``("move", (x, y))``, ``("line", (x, y))``,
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
class GradientStopDraw:
    """A gradient's stop, as drawn.

    Attributes:
        offset: Where it lies along the gradient, from 0 (``GradientDraw``'s first point) to 1.
        paint: Its color; between two stops an output blends them evenly.
    """

    offset: float
    paint: Paint


@dataclass(frozen=True, slots=True)
class GradientDraw:
    """A gradient fill, as drawn (§4.22), in the frame of the shape's parts (``ShapeDraw.parts``).

    Its stops are as Excel blends them: a two-color gradient comes out as stops along Excel's
    curve (each channel moving as ``1 - u^1.86`` from its higher end), so that an output only
    blends neighboring stops evenly; a gradient of three colors or more blends them evenly as
    the file gives them. The same on every platform.

    Attributes:
        kind: ``linear``: from (``x1``, ``y1``) to (``x2``, ``y2``), constant across;
            ``circle``: circles about (``x1``, ``y1``), offset 1 at (``x2``, ``y2``)'s
            distance; ``rect``: rectangles about (``x1``, ``y1``), offset 1 at the rectangle
            whose corner is (``x2``, ``y2``).
        stops: The stops, by offset.
        x1: The first point's x, in points from the box's center.
        y1: The first point's y.
        x2: The second point's x.
        y2: The second point's y.
    """

    kind: Literal["linear", "circle", "rect"]
    stops: tuple[GradientStopDraw, ...]
    x1: float
    y1: float
    x2: float
    y2: float


@dataclass(frozen=True, slots=True)
class GlowDraw:
    """A shape's glow, as drawn (§4.22).

    Its silhouette blurred, the blurred coverage multiplied by ``gain`` and capped at 1, in
    ``paint``, under the shape. The same on every platform.

    Attributes:
        blur: The standard deviation of the Gaussian blur, in points (0.4 of the glow's radius).
        paint: Its color.
        gain: What the blurred coverage is multiplied by before it is capped at 1.
    """

    blur: float
    paint: Paint
    gain: float


@dataclass(frozen=True, slots=True)
class ReflectionDraw:
    """A shape's reflection, as drawn (§4.22).

    The shape mirrored about its frame's bottom edge, ``gap`` below it, blurred, its opacity
    running from ``start_alpha`` at its top to ``end_alpha`` at ``end`` of its height and 0 past
    it. The same on every platform.

    Attributes:
        gap: The distance between the shape's bottom edge and the reflection's top, in points.
        blur: The standard deviation of the Gaussian blur, in points (half the file's radius).
        start_alpha: The opacity at the reflection's top.
        end_alpha: The opacity at ``end``.
        end: Where the reflection ends, as a share of its height.
    """

    gap: float
    blur: float
    start_alpha: float
    end_alpha: float
    end: float


@dataclass(frozen=True, slots=True)
class PathDraw:
    """One path of a shape or a control as drawn: its outline, what fills it, what strokes it.

    Attributes:
        path: The outline: a shape's in points from its box's center, before it is flipped and
            turned; a control's in points from its box's top-left corner.
        fill: The paint inside it, resolved (a color or a gradient), or ``None``. Where a
            preset's definition gives a path a fill mode instead of a color (``darken``,
            ``lighten``: a cube's faces, a can's top), the layout has applied it.
        line: Its stroke, or ``None`` where the path is not stroked.
    """

    path: tuple[PathCommand, ...]
    fill: Paint | GradientDraw | None = None
    line: LineDraw | None = None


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
        parts: What it draws, back to front: each path with its fill and outline, in points
            with the origin at the box's center, in its frame before it is flipped and turned:
            an output flips it, then turns it about the center, as ``flip_h``, ``flip_v`` and
            ``rotation`` say. A preset of one path has one part.
        shadow: Its outer shadow, or ``None``.
        glow: Its glow, or ``None``.
        inner_shadow: Its inner shadow, or ``None``: the shape's outside moved by (``-dx``,
            ``-dy``), blurred and kept inside the path, so that it darkens the side (``dx``,
            ``dy``) points to; over the fill.
        reflection: Its reflection, or ``None``.
        text: Its text as laid out (``ShapeTextDraw``), over its parts; ``None`` without text.
    """

    shape: Shape
    left: float
    top: float
    width: float
    height: float
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    parts: tuple[PathDraw, ...] = ()
    shadow: ShadowDraw | None = None
    glow: GlowDraw | None = None
    inner_shadow: ShadowDraw | None = None
    reflection: ReflectionDraw | None = None
    text: ShapeTextDraw | None = None

    @property
    def _path(self) -> tuple[PathCommand, ...]:
        """Every part's path together: the silhouette its effects take."""
        return tuple(command for part in self.parts for command in part.path)

    @property
    def _fill(self) -> Paint | GradientDraw | None:
        """The first part's fill: what its effects take as its paint."""
        return next((p.fill for p in self.parts if p.fill is not None), None)

    @property
    def _line(self) -> LineDraw | None:
        """The first stroked part's line: what its effects and arrowheads take."""
        return next((p.line for p in self.parts if p.line is not None), None)
