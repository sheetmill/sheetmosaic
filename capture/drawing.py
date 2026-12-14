"""Pictures written into a saved workbook: a drawing part, its images and relationships.

openpyxl writes pictures only through Pillow, and loses crop, rotation, flips and alt text; the
capture suites and the tests write the drawing themselves. :func:`png` makes an image of colored
quadrants with the standard library, so that a drawn picture's quadrants show its scale, crop,
rotation and flips at once. :func:`add_pictures` adds one drawing to a sheet of a saved workbook.

All positions are in EMU (12,700 a point), as the file holds them; columns and rows 0-based.
"""

from __future__ import annotations

import re
import struct
import zipfile
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape

from capture import xmlform

EMU = 12_700
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
UNKNOWN = "http://example.com/unknown-drawing-extension"
"""A namespace no Excel knows, for a choice it must skip."""
_REQUIRED = {"a14": "http://schemas.microsoft.com/office/drawing/2010/main"}
REL_IMAGE = f"{R}/image"
REL_DRAWING = f"{R}/drawing"
QUADRANTS = ((255, 0, 0), (0, 160, 0), (0, 0, 255), (255, 192, 0))
"""Red top left, green top right, blue bottom left, gold bottom right."""


def _color(
    colors: tuple[tuple[int, int, int], ...], x: int, y: int, w: int, h: int
) -> tuple[int, ...]:
    if len(colors) == 1:
        return colors[0]
    return colors[(2 if y >= h // 2 else 0) + (1 if x >= w // 2 else 0)]


def png(
    width: int,
    height: int,
    colors: tuple[tuple[int, int, int], ...] = QUADRANTS,
    alpha: int | None = None,
) -> bytes:
    """A PNG of ``width`` by ``height`` pixels: one color, or four quadrants (``QUADRANTS``).

    With ``alpha`` (0 to 255), every pixel has that opacity.
    """
    extra = b"" if alpha is None else bytes((alpha,))
    raw = b"".join(
        b"\x00" + b"".join(bytes(_color(colors, x, y, width, height)) + extra for x in range(width))
        for y in range(height)
    )

    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    header = struct.pack(">IIBBBBB", width, height, 8, 2 if alpha is None else 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", header)
        + chunk(b"IDAT", zlib.compress(raw, 9))
        + chunk(b"IEND", b"")
    )


def bmp(width: int, height: int, colors: tuple[tuple[int, int, int], ...] = QUADRANTS) -> bytes:
    """A 24-bit BMP of the same picture as :func:`png`."""
    stride = (width * 3 + 3) // 4 * 4
    rows = []
    for y in reversed(range(height)):  # bottom-up
        row = b"".join(bytes(reversed(_color(colors, x, y, width, height))) for x in range(width))
        rows.append(row + b"\x00" * (stride - len(row)))
    pixels = b"".join(rows)
    info = struct.pack("<IiiHHIIiiII", 40, width, height, 1, 24, 0, len(pixels), 2835, 2835, 0, 0)
    head = struct.pack("<2sIHHI", b"BM", 14 + len(info) + len(pixels), 0, 0, 14 + len(info))
    return head + info + pixels


def svg(width: int, height: int, colors: tuple[tuple[int, int, int], ...] = QUADRANTS) -> bytes:
    """An SVG of four quadrants (or one color), as :func:`png` draws them."""
    w, h = width / 2, height / 2
    places = ((0, 0), (w, 0), (0, h), (w, h)) if len(colors) == 4 else ((0, 0),)
    sizes = (w, h) if len(colors) == 4 else (width, height)
    rects = "".join(
        f'<rect x="{x:g}" y="{y:g}" width="{sizes[0]:g}" height="{sizes[1]:g}" '
        f'fill="rgb({c[0]},{c[1]},{c[2]})"/>'
        for (x, y), c in zip(places, colors, strict=False)
    )
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}">{rects}</svg>'
    ).encode()


@dataclass(frozen=True)
class Pic:
    """One picture: its anchor, image and how it is shown."""

    anchor: str
    """``twoCell``, ``oneCell`` or ``absolute``."""
    start: tuple[int, int, int, int] = (0, 0, 0, 0)
    """The ``from`` marker: column, column offset, row, row offset (EMU)."""
    end: tuple[int, int, int, int] = (0, 0, 0, 0)
    """The ``to`` marker of a two-cell anchor."""
    ext: tuple[int, int] = (0, 0)
    """Width and height (EMU) of a one-cell or absolute anchor."""
    pos: tuple[int, int] = (0, 0)
    """Left and top (EMU) of an absolute anchor."""
    image: bytes | None = None
    content_type: str = "image/png"
    svg: bytes | None = None
    link: str | None = None
    """A linked image's target (``r:link``, external)."""
    name: str = "Picture"
    description: str | None = None
    hidden: bool = False
    crop: tuple[int, int, int, int] | None = None
    """``a:srcRect`` l, t, r, b in thousandths of a percent."""
    rotation: int = 0
    """Degrees, clockwise."""
    flip_h: bool = False
    flip_v: bool = False
    line: tuple[int, str] | None = None
    """A solid outline: width in EMU and ``RRGGBB``."""
    edit_as: str | None = None
    extra: dict[str, str] = field(default_factory=dict)
    frame: tuple[int, int, int, int] | None = None
    """The shape's own ``a:xfrm`` offset and size (EMU), as Excel writes them; else zeros."""
    fallback: Pic | None = None
    """Written as ``mc:AlternateContent``: this picture's anchor the choice (``requires``), the
    fallback's anchor the fallback."""
    requires: str = "a14"
    """The choice's ``Requires`` prefix: ``a14`` (which Excel knows) or one it does not."""


@dataclass(frozen=True)
class Shape:
    """A rectangle (or another preset) of one solid fill and no outline, anchored as :class:`Pic`.

    The anchor fields are :class:`Pic`'s; a group's member uses ``frame`` only.
    """

    anchor: str = "twoCell"
    start: tuple[int, int, int, int] = (0, 0, 0, 0)
    end: tuple[int, int, int, int] = (0, 0, 0, 0)
    ext: tuple[int, int] = (0, 0)
    pos: tuple[int, int] = (0, 0)
    fill: str | None = "000000"
    """``RRGGBB``, or ``None`` for ``a:noFill``."""
    geometry: str = "rect"
    adjust: tuple[tuple[str, int], ...] = ()
    """The preset's adjust values (``a:gd``), each a name and its ``val``."""
    alpha: int | None = None
    """The fill's opacity in thousandths of a percent (``a:alpha``), or ``None``."""
    line: tuple[int, str] | None = None
    """An outline: width in EMU and ``RRGGBB``; ``None`` for ``a:ln`` of ``a:noFill``."""
    dash: str | None = None
    """The outline's preset dash (``a:prstDash val``)."""
    head: tuple[str, str, str] | None = None
    """The outline's head end: type, width and length (``a:headEnd``)."""
    tail: tuple[str, str, str] | None = None
    """The outline's tail end, as ``head``."""
    shadow: tuple[int, int, int, str, int] | None = None
    """An outer shadow: blur and distance in EMU, direction in degrees, ``RRGGBB`` and opacity in
    thousandths of a percent."""
    body: str | None = None
    """The shape's text as written (``xdr:txBody``), or ``None``."""
    paint: str | None = None
    """The fill, outline and effects as written after ``a:prstGeom``, in place of those the
    fields above write (a gradient, effects)."""
    name: str = "Shape"
    hidden: bool = False
    rotation: int = 0
    flip_h: bool = False
    flip_v: bool = False
    frame: tuple[int, int, int, int] | None = None
    """``a:xfrm`` offset and size (EMU); a group's member is placed by it."""
    edit_as: str | None = None


@dataclass(frozen=True)
class Group:
    """A group shape (``xdr:grpSp``) of members in z-order, anchored as :class:`Pic`.

    ``frame`` is the group's own offset and size, ``child`` its child offset and extent (EMU), the
    space its members' frames are in.
    """

    anchor: str = "twoCell"
    start: tuple[int, int, int, int] = (0, 0, 0, 0)
    end: tuple[int, int, int, int] = (0, 0, 0, 0)
    ext: tuple[int, int] = (0, 0)
    pos: tuple[int, int] = (0, 0)
    members: tuple[Pic | Shape | Group, ...] = ()
    frame: tuple[int, int, int, int] = (0, 0, 0, 0)
    child: tuple[int, int, int, int] = (0, 0, 0, 0)
    name: str = "Group"
    hidden: bool = False
    rotation: int = 0
    flip_h: bool = False
    flip_v: bool = False
    edit_as: str | None = None


Drawn = Pic | Shape | Group
"""An anchored object :func:`add_pictures` writes."""


def _xfrm(tag: str, obj: Pic | Shape | Group, frame: tuple[int, int, int, int] | None) -> str:
    rot = f' rot="{obj.rotation * 60000}"' if obj.rotation else ""
    flips = (' flipH="1"' if obj.flip_h else "") + (' flipV="1"' if obj.flip_v else "")
    x, y, cx, cy = frame or (0, 0, 0, 0)
    inner = f'<a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/>'
    if isinstance(obj, Group):
        c = obj.child
        inner += f'<a:chOff x="{c[0]}" y="{c[1]}"/><a:chExt cx="{c[2]}" cy="{c[3]}"/>'
    return f"<{tag}{rot}{flips}>{inner}</{tag}>"


def _shape(k: int, shape: Shape) -> str:
    hidden = ' hidden="1"' if shape.hidden else ""
    return (
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{k + 2}" '
        f'name="{_attr(shape.name)} {k + 1}"{hidden}/><xdr:cNvSpPr/></xdr:nvSpPr>'
        f"<xdr:spPr>{_xfrm('a:xfrm', shape, shape.frame)}"
        f'<a:prstGeom prst="{shape.geometry}">{_adjust(shape)}</a:prstGeom>'
        f"{shape.paint or _fill(shape) + _line(shape) + _shadow(shape)}</xdr:spPr>"
        f"{shape.body or ''}</xdr:sp>"
    )


def _adjust(shape: Shape) -> str:
    guides = "".join(f'<a:gd name="{n}" fmla="val {v}"/>' for n, v in shape.adjust)
    return f"<a:avLst>{guides}</a:avLst>"


def _fill(shape: Shape) -> str:
    if shape.fill is None:
        return "<a:noFill/>"
    alpha = f'<a:alpha val="{shape.alpha}"/>' if shape.alpha is not None else ""
    if alpha:
        return f'<a:solidFill><a:srgbClr val="{shape.fill}">{alpha}</a:srgbClr></a:solidFill>'
    return f'<a:solidFill><a:srgbClr val="{shape.fill}"/></a:solidFill>'


def _line(shape: Shape) -> str:
    if shape.line is None:
        return "<a:ln><a:noFill/></a:ln>"
    width, color = shape.line
    dash = f'<a:prstDash val="{shape.dash}"/>' if shape.dash else ""
    ends = "".join(
        f'<a:{tag} type="{e[0]}" w="{e[1]}" len="{e[2]}"/>'
        for tag, e in (("headEnd", shape.head), ("tailEnd", shape.tail))
        if e is not None
    )
    return (
        f'<a:ln w="{width}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{dash}{ends}'
        "</a:ln>"
    )


def _shadow(shape: Shape) -> str:
    if shape.shadow is None:
        return ""
    blur, distance, direction, color, alpha = shape.shadow
    return (
        f'<a:effectLst><a:outerShdw blurRad="{blur}" dist="{distance}" dir="{direction * 60000}" '
        f'algn="tl" rotWithShape="0"><a:srgbClr val="{color}"><a:alpha val="{alpha}"/>'
        "</a:srgbClr></a:outerShdw></a:effectLst>"
    )


def _group(k: int, group: Group, members: str) -> str:
    hidden = ' hidden="1"' if group.hidden else ""
    return (
        f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{k + 2}" name="{_attr(group.name)} {k + 1}"'
        f"{hidden}/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
        f"<xdr:grpSpPr>{_xfrm('a:xfrm', group, group.frame)}</xdr:grpSpPr>{members}</xdr:grpSp>"
    )


_EXTENSIONS = {"image/png": "png", "image/jpeg": "jpeg", "image/gif": "gif", "image/bmp": "bmp",
               "image/svg+xml": "svg"}  # fmt: skip
_MORE_EXTENSIONS = {"image/x-emf": "emf"}
"""Types whose default goes into ``[Content_Types].xml`` only where a picture has one."""


def _marker(tag: str, m: tuple[int, int, int, int]) -> str:
    return (
        f"<xdr:{tag}><xdr:col>{m[0]}</xdr:col><xdr:colOff>{m[1]}</xdr:colOff>"
        f"<xdr:row>{m[2]}</xdr:row><xdr:rowOff>{m[3]}</xdr:rowOff></xdr:{tag}>"
    )


def _attr(text: str) -> str:
    return escape(text, {'"': "&quot;"})


def _pic(k: int, pic: Pic, embed: str | None, link: str | None, svg_id: str | None) -> str:
    descr = f' descr="{_attr(pic.description)}"' if pic.description is not None else ""
    hidden = ' hidden="1"' if pic.hidden else ""
    blip = "<a:blip"
    if embed:
        blip += f' r:embed="{embed}"'
    if link:
        blip += f' r:link="{link}"'
    if svg_id:
        blip += (
            f'><a:extLst><a:ext uri="{SVG_EXT}"><asvg:svgBlip xmlns:asvg="{ASVG}" '
            f'r:embed="{svg_id}"/></a:ext></a:extLst></a:blip>'
        )
    else:
        blip += "/>"
    crop = ""
    if pic.crop is not None:
        left, top, right, bottom = pic.crop
        crop = f'<a:srcRect l="{left}" t="{top}" r="{right}" b="{bottom}"/>'
    xfrm = ""
    rot = f' rot="{pic.rotation * 60000}"' if pic.rotation else ""
    flips = (' flipH="1"' if pic.flip_h else "") + (' flipV="1"' if pic.flip_v else "")
    if rot or flips or pic.frame is not None:
        x, y, cx, cy = pic.frame or (0, 0, 0, 0)
        xfrm = f'<a:xfrm{rot}{flips}><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
    line = ""
    if pic.line is not None:
        width, color = pic.line
        fill = f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        line = f'<a:ln w="{width}">{fill}</a:ln>'
    return (
        f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{k + 2}" name="{_attr(pic.name)} {k + 1}"'
        f"{descr}{hidden}/>"
        "<xdr:cNvPicPr/></xdr:nvPicPr>"
        f"<xdr:blipFill>{blip}{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
        f'<xdr:spPr>{xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{line}</xdr:spPr>'
        "</xdr:pic>"
    )


def _anchor(k: int, pic: Pic, embed: str | None, link: str | None, svg_id: str | None) -> str:
    return _anchored(pic, _pic(k, pic, embed, link, svg_id))


def _anchored(pic: Pic | Shape | Group, element: str) -> str:
    body = element + "<xdr:clientData/>"
    if pic.anchor == "twoCell":
        edit = f' editAs="{pic.edit_as}"' if pic.edit_as else ""
        return (
            f"<xdr:twoCellAnchor{edit}>{_marker('from', pic.start)}{_marker('to', pic.end)}"
            f"{body}</xdr:twoCellAnchor>"
        )
    ext = f'<xdr:ext cx="{pic.ext[0]}" cy="{pic.ext[1]}"/>'
    if pic.anchor == "oneCell":
        return f"<xdr:oneCellAnchor>{_marker('from', pic.start)}{ext}{body}</xdr:oneCellAnchor>"
    pos = f'<xdr:pos x="{pic.pos[0]}" y="{pic.pos[1]}"/>'
    return f"<xdr:absoluteAnchor>{pos}{ext}{body}</xdr:absoluteAnchor>"


def add_pictures(path: Path, pictures: list[Drawn] | tuple[Drawn, ...], sheet: int = 1) -> None:
    """Add a drawing holding ``pictures`` (in z-order) to sheet ``sheet`` of the saved workbook.

    Shapes and groups (:class:`Shape`, :class:`Group`) take their places among the pictures; a
    group's members get ids after every top-level object's.
    """
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    names = {info.filename for info, _ in items}
    drawing = f"xl/drawings/drawing{sheet}.xml"
    if drawing in names:
        raise ValueError(f"{drawing} exists already")
    rels: list[str] = []
    media: dict[str, bytes] = {}

    ids = [len(pictures)]

    def member(obj: Drawn) -> str:
        k = ids[0]
        ids[0] += 1
        if isinstance(obj, Shape):
            return _shape(k, obj)
        if isinstance(obj, Group):
            return _group(k, obj, "".join(member(m) for m in obj.members))
        return element(k, obj, f"m{k}")

    def written(k: int, pic: Drawn, tag: str = "") -> str:
        if isinstance(pic, Shape):
            return _anchored(pic, _shape(k, pic))
        if isinstance(pic, Group):
            return _anchored(pic, _group(k, pic, "".join(member(m) for m in pic.members)))
        return _anchored(pic, element(k, pic, tag))

    def element(k: int, pic: Pic, tag: str = "") -> str:
        embed = link = svg_id = None
        if pic.image is not None:
            ext = _EXTENSIONS.get(pic.content_type) or _MORE_EXTENSIONS[pic.content_type]
            name = f"image{sheet}_{k + 1}{tag}.{ext}"
            media[f"xl/media/{name}"] = pic.image
            embed = f"rId{len(rels) + 1}"
            rels.append(f'<Relationship Id="{embed}" Type="{REL_IMAGE}" Target="../media/{name}"/>')
        if pic.svg is not None:
            name = f"image{sheet}_{k + 1}{tag}s.svg"
            media[f"xl/media/{name}"] = pic.svg
            svg_id = f"rId{len(rels) + 1}"
            rels.append(
                f'<Relationship Id="{svg_id}" Type="{REL_IMAGE}" Target="../media/{name}"/>'
            )
        if pic.link is not None:
            link = f"rId{len(rels) + 1}"
            rels.append(
                f'<Relationship Id="{link}" Type="{REL_IMAGE}" Target="{pic.link}" '
                'TargetMode="External"/>'
            )
        return _pic(k, pic, embed, link, svg_id)

    anchors = []
    for k, pic in enumerate(pictures):
        markup = written(k, pic)
        if isinstance(pic, Pic) and pic.fallback is not None:
            markup = (
                f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="{pic.requires}" '
                f'xmlns:{pic.requires}="{_REQUIRED.get(pic.requires, UNKNOWN)}">{markup}'
                f"</mc:Choice><mc:Fallback>{written(k, pic.fallback, 'f')}</mc:Fallback>"
                "</mc:AlternateContent>"
            )
        anchors.append(markup)
    drawing_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">{"".join(anchors)}</xdr:wsDr>'
    )
    drawing_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{''.join(rels)}</Relationships>"
    )
    sheet_part = f"xl/worksheets/sheet{sheet}.xml"
    sheet_rels = f"xl/worksheets/_rels/sheet{sheet}.xml.rels"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == sheet_part:
                text = xmlform.standard_form(data.decode("utf-8"))
                tag = '<drawing r:id="rIdDrawing1"/>'
                if 'xmlns:r="' not in text.split(">", 2)[1] + text.split(">", 2)[0]:
                    text = text.replace("<worksheet ", f'<worksheet xmlns:r="{R}" ', 1)
                # <drawing> goes after the page setup and breaks, before legacyDrawing and extLst
                later = (
                    "legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|"
                    "webPublishItems|tableParts|extLst"
                )
                anchor = re.search(rf"<({later})\b", text)
                at = anchor.start() if anchor else text.rindex("</worksheet>")
                data = (text[:at] + tag + text[at:]).encode("utf-8")
            elif info.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                used = {n.rpartition(".")[2] for n in media}
                more = {ct: ext for ct, ext in _MORE_EXTENSIONS.items() if ext in used}
                defaults = "".join(
                    f'<Default Extension="{ext}" ContentType="{ct}"/>'
                    for ct, ext in {**_EXTENSIONS, **more}.items()
                    if f'Extension="{ext}"' not in text
                )
                override = (
                    f'<Override PartName="/{drawing}" '
                    'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
                )
                data = text.replace("</Types>", defaults + override + "</Types>").encode("utf-8")
            elif info.filename == sheet_rels:
                text = data.decode("utf-8")
                rel = (
                    f'<Relationship Id="rIdDrawing1" Type="{REL_DRAWING}" '
                    f'Target="../drawings/drawing{sheet}.xml"/>'
                )
                data = text.replace("</Relationships>", rel + "</Relationships>").encode("utf-8")
            archive.writestr(info, data)
        if sheet_rels not in names:
            archive.writestr(
                sheet_rels,
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rIdDrawing1" Type="{REL_DRAWING}" '
                f'Target="../drawings/drawing{sheet}.xml"/></Relationships>',
            )
        archive.writestr(drawing, drawing_xml)
        archive.writestr(f"xl/drawings/_rels/drawing{sheet}.xml.rels", drawing_rels)
        for name, data in media.items():
            archive.writestr(name, data)
