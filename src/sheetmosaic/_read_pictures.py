"""A sheet's pictures and shapes from xlio's drawing (§4.22); pictures' bytes left in the book."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

import xlio

from sheetmosaic._picture_model import Image, Picture
from sheetmosaic._shape_model import GroupLevel, Shape


def read_pictures(
    source: xlio.Sheet, parts: Any, closed: Callable[[], bool] = lambda: False
) -> tuple[Picture, ...]:
    """The sheet's pictures in z-order (``read_drawing``'s first part)."""
    return read_drawing(source, parts, closed)[0]


def read_drawing(
    source: xlio.Sheet, parts: Any, closed: Callable[[], bool] = lambda: False
) -> tuple[tuple[Picture, ...], tuple[Shape, ...]]:
    """The sheet's pictures and shapes, each in z-order; a group's members in its place.

    Each picture can read its image from ``parts`` on demand; ``closed`` tells whether the book
    has been closed, after which nothing can be read. A member keeps its group's anchor and the
    groups it lies in (``_groups``), from which the layout places it; a member with no frame
    (no ``a:xfrm``, or a group of no child extent) is not read, and is reported (``_detect``).
    Charts and the drawing's other objects are reported, not read. An image part the package
    lacks reads as no image.
    """
    drawing = source.drawing
    if drawing is None:
        return (), ()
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
            for member in item.children:
                if member.frame is None:
                    continue
                frame = (member.frame, item.rotation, item.flip_h, item.flip_v)
                inner.append((member, (*level, frame), hidden))
            todo.extend(reversed(inner))
            continue
        if item.kind == "picture" and item.picture is not None:
            found = _picture(item, item.picture, parts, closed, order, groups, group_hidden)
            pictures.append(found)
        elif item.kind in ("shape", "connector"):
            shapes.append(_shape(item, order, groups, group_hidden))
        else:
            continue
        order += 1
    return tuple(pictures), tuple(shapes)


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
    item: xlio.DrawingObject, order: int, groups: tuple[GroupLevel, ...], group_hidden: bool
) -> Shape:
    element = item.element
    found = plain(element) if element is not None and item.kind == "shape" else None
    return Shape(
        anchor=item.anchor,
        kind="connector" if item.kind == "connector" else "shape",
        geometry=_geometry(element),
        name=item.name,
        description=item.description,
        title=item.title,
        hidden=item.hidden,
        rotation=item.rotation,
        flip_h=item.flip_h,
        flip_v=item.flip_v,
        _fill=found[1] if found is not None else None,
        _drawn=found is not None,
        _order=order,
        _groups=groups,
        _group_hidden=group_hidden,
    )


def _local(element: Any) -> str:
    return str(element.tag).rpartition("}")[2]


def _child(element: Any, name: str) -> Any:
    return next((c for c in element if _local(c) == name), None)


def _geometry(element: Any) -> str | None:
    if element is None:
        return None
    properties = _child(element, "spPr")
    preset = _child(properties, "prstGeom") if properties is not None else None
    return preset.get("prst") if preset is not None else None


_FILLS = frozenset({"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"})
_HEX = frozenset("0123456789ABCDEFabcdef")


def plain(element: Any) -> tuple[bool, str | None] | None:
    """A shape the layout draws so far, and its fill; ``None`` for any other shape.

    ``(True, "RRGGBB")``, or ``(True, None)`` for no fill; any other shape is reported
    (``drawing.shape``). So far: a rectangle (``prstGeom prst="rect"``) without a theme style
    (``xdr:style``), filled with one solid ``srgbClr`` and no color modifiers, or with
    ``noFill``; its outline ``a:ln`` of ``noFill``; no effects, 3-D or text. As captured on
    Windows (``windows/drawing_layers``).
    """
    if _local(element) != "sp" or _child(element, "style") is not None:
        return None
    properties = _child(element, "spPr")
    if properties is None or _geometry(element) != "rect":
        return None
    fills = [c for c in properties if _local(c) in _FILLS]
    if len(fills) != 1:
        return None
    color = None
    if _local(fills[0]) == "solidFill":
        rgb = list(fills[0])
        if len(rgb) != 1 or _local(rgb[0]) != "srgbClr" or len(rgb[0]):
            return None
        value = rgb[0].get("val") or ""
        if len(value) != 6 or not set(value) <= _HEX:
            return None
        color = value.upper()
    elif _local(fills[0]) != "noFill":
        return None
    line = _child(properties, "ln")
    if line is None or [_local(c) for c in line] != ["noFill"]:
        return None
    effects = _child(properties, "effectLst")
    if (effects is not None and len(effects)) or any(
        _local(c) in ("effectDag", "scene3d", "sp3d") for c in properties
    ):
        return None
    body = _child(element, "txBody")
    if body is not None and any((t.text or "").strip() for t in body.iter() if _local(t) == "t"):
        return None
    return True, color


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
