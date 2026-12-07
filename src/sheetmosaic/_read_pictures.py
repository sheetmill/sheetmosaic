"""A sheet's pictures from xlio's drawing (§4.22): what they are, their bytes left in the book."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

import xlio

from sheetmosaic._picture_model import Image, Picture


def read_pictures(
    source: xlio.Sheet, parts: Any, closed: Callable[[], bool] = lambda: False
) -> tuple[Picture, ...]:
    """The sheet's pictures in z-order, each able to read its image from ``parts`` on demand.

    ``closed`` tells whether the book has been closed, after which nothing can be read. Only
    ``xdr:pic`` objects: charts, shapes and the drawing's other objects are reported, not read
    (``_detect``). An image part the package lacks reads as no image.
    """
    drawing = source.drawing
    if drawing is None:
        return ()
    found = []
    for item in drawing.objects:
        picture = item.picture
        if item.kind != "picture" or picture is None:
            continue
        found.append(
            Picture(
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
                _load=Loader(
                    parts, picture.embed_part, picture.svg_part, picture.content_type, closed
                ),
            )
        )
    return tuple(found)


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
