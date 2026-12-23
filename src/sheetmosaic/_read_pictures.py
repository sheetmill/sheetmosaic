"""A sheet's pictures and shapes from xlio's drawing (§4.22); pictures' bytes left in the book."""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import replace
from typing import Any

import xlio

from sheetmosaic._picture_model import Image, Picture
from sheetmosaic._preset_geometry import custom
from sheetmosaic._read_shape_text import body
from sheetmosaic._shape_draw import drawable
from sheetmosaic._shape_model import GroupLevel, Shape
from sheetmosaic._shape_theme import NO_THEME, ShapeTheme, styled


def read_pictures(
    source: xlio.Sheet, parts: Any, closed: Callable[[], bool] = lambda: False
) -> tuple[Picture, ...]:
    """The sheet's pictures in z-order (``read_drawing``'s first part)."""
    return read_drawing(source, parts, closed)[0]


def read_drawing(
    source: xlio.Sheet,
    parts: Any,
    closed: Callable[[], bool] = lambda: False,
    theme: ShapeTheme = NO_THEME,
) -> tuple[tuple[Picture, ...], tuple[Shape, ...], dict[int, int]]:
    """The sheet's pictures and shapes, each in z-order; a group's members in its place.

    Each picture can read its image from ``parts`` on demand; ``closed`` tells whether the book
    has been closed, after which nothing can be read. A member keeps its group's anchor and the
    groups it lies in (``_groups``), from which the layout places it; a member with no frame
    (no ``a:xfrm``, or a group of no child extent) is not read, and is reported (``_detect``).
    The drawing's other objects are left to the modules that read them (charts, ``_read_charts``)
    or to report them. An image part the package
    lacks reads as no image. A shape's theme style and scheme colors are resolved through
    ``theme`` (``_shape_theme.styled``). A form control's entry in the drawing part (a hidden
    shape linked to its VML shape, ``a14:compatExt``) is not a shape: the third part gives its
    place in the z-order by its VML shape's number; a chart's frame outside a group takes its
    place under a negative key (``chart_order``).
    """
    drawing = source.drawing
    if drawing is None:
        return (), (), {}
    controls: dict[int, int] = {}
    pictures: list[Picture] = []
    shapes: list[Shape] = []
    order = 0
    todo: list[tuple[xlio.DrawingObject, tuple[GroupLevel, ...], bool]] = [
        (item, (), False) for item in reversed(drawing.objects)
    ]
    while todo:  # depth first, in file order, without recursion
        item, groups, group_hidden = todo.pop()
        if item.kind == "group":
            level = groups
            hidden = group_hidden or item.hidden
            inner = []
            aspect = _child_aspect(item.element)
            for member in item.children:
                if member.frame is None:
                    continue
                frame = (member.frame, item.rotation, item.flip_h, item.flip_v, aspect)
                inner.append((member, (*level, frame), hidden))
            todo.extend(reversed(inner))
            continue
        if item.diagram is not None:
            members = diagram_shapes(item)
            extent = _extent([box for _, box, _ in members])
            for member, box, text_box in members:
                shape = _shape(member, order, groups, group_hidden or item.hidden, theme)
                shapes.append(replace(shape, _diagram=box, _text_box=text_box,
                                      _drawing_extent=extent))  # fmt: skip
                order += 1
            continue
        if item.kind == "picture" and item.picture is not None:
            found = _picture(item, item.picture, parts, closed, order, groups, group_hidden)
            pictures.append(found)
        elif (number := control_entry(item)) is not None:
            controls.setdefault(number, order)
        elif item.kind in ("shape", "connector") and not _placeholder(item):
            shapes.append(_shape(item, order, groups, group_hidden, theme))
        elif item.kind == "chart" and not groups:
            controls.setdefault(_chart_key(item), order)
        else:
            continue
        order += 1
    return tuple(pictures), tuple(shapes), controls


def _chart_key(item: xlio.DrawingObject) -> int:
    """A chart frame's key among the orders ``read_drawing`` gives (below every control's)."""
    return -(1 << 40) - (item.id if item.id is not None and item.id >= 0 else 0)


def chart_order(frame: xlio.DrawingObject | None, order: dict[int, int]) -> int | None:
    """A chart frame's place among the drawing's objects, from ``read_drawing``'s third part."""
    return None if frame is None else order.get(_chart_key(frame))


Box = tuple[float, float, float, float]


def diagram_shapes(item: xlio.DrawingObject) -> list[tuple[xlio.DrawingObject, Box, Box | None]]:
    """A SmartArt diagram's saved shapes (``dsp:sp``), each as a shape in the diagram's frame.

    Excel saves a diagram drawn beside its data (``dsp:drawing``) and draws it as saved
    (captured on both platforms, ``smartart``). Each shape carries the frame's anchor, with its
    box and its text's box (``dsp:txXfrm``) in points from the frame's top left. A shape whose
    box is not given is left out.
    """
    if item.diagram is None:
        return []
    return [
        (xlio.DrawingObject(anchor=item.anchor, kind="shape", id=found.id, name=found.name,
                            hidden=item.hidden, rotation=found.rotation, flip_h=found.flip_h,
                            flip_v=found.flip_v, shape=found.shape, element=found.source),
         _points(found.box), _points(found.text_box) if found.text_box is not None else None)
        for found in item.diagram.shapes
        if found.box is not None and found.shape is not None
    ]  # fmt: skip


def _extent(boxes: list[Box]) -> Box | None:
    """The extent of boxes (left, top, right, bottom), or ``None`` for none."""
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[0] + b[2] for b in boxes), max(b[1] + b[3] for b in boxes))  # fmt: skip


def _points(box: tuple[int, int, int, int]) -> Box:
    left, top, width, height = box
    return left / 12700, top / 12700, width / 12700, height / 12700


def unread_diagrams(drawing: xlio.Drawing | None) -> int:
    """SmartArt diagrams without a saved drawing to draw (``drawing.other``), groups searched."""
    count = 0
    todo = list(drawing.objects) if drawing is not None else []
    while todo:
        item = todo.pop()
        todo.extend(item.children)
        count += item.diagram is not None and not diagram_shapes(item)
    return count


def _child_aspect(element: Any) -> float:
    """A group's child space's width over its height (``a:chExt``), 1 where it gives none."""
    properties = (
        next((c for c in element if _local(c) == "grpSpPr"), None) if element is not None else None
    )
    xfrm = (
        next((c for c in properties if _local(c) == "xfrm"), None)
        if properties is not None
        else None
    )
    extent = next((c for c in xfrm if _local(c) == "chExt"), None) if xfrm is not None else None
    try:
        cx, cy = int(extent.get("cx", "")), int(extent.get("cy", ""))  # type: ignore[union-attr]
    except (AttributeError, ValueError):
        return 1.0
    return cx / cy if cx > 0 and cy > 0 else 1.0


def control_entry(item: xlio.DrawingObject) -> int | None:
    """The VML shape number of the form control this drawing object stands for, else ``None``.

    Excel saves each form control in the drawing part too, as a hidden shape whose
    ``a14:compatExt`` names the control's VML shape (``_x0000_s1025``).
    """
    if item.kind not in ("shape", "connector") or item.element is None:
        return None
    for found in item.element.iter():
        if _local(found) == "compatExt":
            match = re.search(r"_s(\d{1,9})$", found.get("spid") or "")
            return int(match.group(1)) if match else None
    return None


def _picture(
    item: xlio.DrawingObject,
    picture: Any,
    parts: Any,
    closed: Callable[[], bool],
    order: int,
    groups: tuple[GroupLevel, ...],
    group_hidden: bool,
) -> Picture:
    return Picture(
        anchor=item.anchor,
        name=item.name,
        description=item.description,
        title=item.title,
        hidden=item.hidden,
        content_type=picture.content_type,
        link_target=picture.link_target,
        link_external=picture.link_external,
        crop=picture.crop,
        rotation=picture.rotation,
        flip_h=picture.flip_h,
        flip_v=picture.flip_v,
        _lined=_has_line(picture.line),
        _load=Loader(parts, picture.embed_part, picture.svg_part, picture.content_type, closed),
        _order=order,
        _groups=groups,
        _group_hidden=group_hidden,
    )


def _shape(
    item: xlio.DrawingObject,
    order: int,
    groups: tuple[GroupLevel, ...],
    group_hidden: bool,
    theme: ShapeTheme,
) -> Shape:
    found = item.shape
    drawn = styled(item, theme)
    return Shape(
        anchor=item.anchor,
        kind="connector" if item.kind == "connector" else "shape",
        geometry=found.geometry if found is not None else None,
        name=item.name,
        description=item.description,
        title=item.title,
        hidden=item.hidden,
        rotation=item.rotation,
        flip_h=item.flip_h,
        flip_v=item.flip_v,
        text=_text(found.text if found is not None else None),
        _fill=drawn.fill,
        _outline=drawn.outline,
        _shadow=drawn.shadow,
        _effects=drawn.effects,
        _effect_list=drawn.effect_list,
        _adjustments=found.adjustments if found is not None else (),
        _drawn=drawable(item, drawn),
        _order=order,
        _groups=groups,
        _group_hidden=group_hidden,
        _body=body(found.text, found.style, theme) if found is not None else None,
        _custom=(custom(found.custom_geometry)
                 if found is not None and found.custom_geometry is not None else None),
    )  # fmt: skip


def _text(body: Any) -> str | None:
    """A text body's text, or ``None`` for no body or no text.

    Paragraphs are joined by line feeds, and a line break is a line feed.
    """
    if body is None:
        return None
    text = "\n".join(
        "".join("\n" if run.kind == "br" else run.text for run in paragraph.runs)
        for paragraph in body.paragraphs
    )
    return text if text.strip() else None


def _local(element: Any) -> str:
    return str(element.tag).rpartition("}")[2]


def undrawn_shapes(drawing: xlio.Drawing | None, theme: ShapeTheme = NO_THEME) -> int:
    """How many of a drawing's shapes and connectors the layout does not draw.

    Those :func:`~sheetmosaic._shape_draw.drawable` refuses, and a group's member without a frame,
    which is not read (``read_drawing``); each is reported (``drawing.shape``).
    """
    if drawing is None:
        return 0
    count = 0
    todo: list[tuple[xlio.DrawingObject, bool]] = [(item, True) for item in drawing.objects]
    while todo:
        item, placed = todo.pop()
        if item.kind == "group":
            todo.extend((member, placed and member.frame is not None) for member in item.children)
        elif item.diagram is not None:
            todo.extend((member, placed) for member, _, _ in diagram_shapes(item))
        elif item.kind in ("shape", "connector") and control_entry(item) is None:
            count += not _placeholder(item) and not (placed and drawable(item, styled(item, theme)))
    return count


def _placeholder(item: xlio.DrawingObject) -> bool:
    """Whether a shape is the placeholder that stands for a timeline or slicer.

    xlio reads a timeline's frame from its fallback, a text box for applications without
    timelines, and names the timeline it stands for; Excel draws the timeline, never the box.
    """
    return item.timeline is not None or item.slicer is not None


class Loader:
    """Reads a picture's image from the book's parts (``Picture._load``).

    What an output needs to know before it reads (an SVG version; a closed book) is told
    without reading, so that the census reads no image.
    """

    __slots__ = ("_closed", "_embed", "_media_type", "_parts", "_svg", "svg")

    def __init__(
        self,
        parts: Any,
        embed: str | None,
        svg: str | None,
        media_type: str | None,
        closed: Callable[[], bool],
    ) -> None:
        self._parts = parts
        self._embed = embed
        self.svg = svg is not None
        """Whether the picture has an SVG version (``asvg:svgBlip``)."""
        self._svg = svg
        self._media_type = media_type
        self._closed = closed

    def closed(self) -> bool:
        """Whether the book is closed, so that the image cannot be read."""
        return self._closed()

    def __call__(self) -> Image | None:
        if self._embed is None and self._svg is None:
            return None
        data = _read(self._parts, self._embed)
        vector = _read(self._parts, self._svg)
        if data is None and vector is None:
            return None
        return Image(self._media_type, data or b"", vector)


def _read(parts: Any, name: str | None) -> bytes | None:
    if name is None:
        return None
    try:
        return bytes(parts.read(name))
    except KeyError:  # a relationship to a part the package lacks
        return None


def _has_line(line: Any) -> bool:
    """Whether xlio's raw outline may draw a line: any but an ``a:ln`` of ``a:noFill``.

    What Excel draws for an ``a:ln`` without a fill, or for a style's ``lnRef``, is not captured
    in this repository yet, so either is reported.
    """
    if line is None:
        return False
    if str(line.tag).rpartition("}")[2] != "ln":
        return True
    return not any(str(child.tag).rpartition("}")[2] == "noFill" for child in line)
