"""The bitmap a metafile wraps: an EMF that draws one bitmap and nothing else, as a PNG (§4.22).

Most metafile pictures in older workbooks are not drawings: a program pasted a bitmap, and the
EMF around it holds one ``EMR_STRETCHDIBITS`` that copies the whole bitmap (raster operation
``SRCCOPY``), and otherwise only state (the mapping mode, window and viewport, a world transform,
clip rectangles, objects created and selected, comments). :func:`unwrap` walks such an EMF,
follows the state that places and clips the bitmap, decodes the bitmap (1, 4, 8, 16, 24 or 32
bits a pixel, uncompressed or RLE), and gives it as a PNG with the rectangle it covers in the
metafile's frame. Anything else (a record that draws, a second bitmap, another raster operation,
EMF+ records, a malformed record) is refused with its reason, and the picture stays a placeholder.

The file is untrusted: every count, offset and size is checked against the bytes there are, the
bitmap's pixels are bounded (``MAX_PIXELS``), and nothing is allocated from a count before it is.
"""

from __future__ import annotations

import math
import struct
import zlib
from dataclasses import dataclass

MAX_PIXELS = 16_000_000
"""The most pixels a bitmap may have to be unwrapped (4,000 by 4,000), about 48 MB decoded."""
MAX_SAVED = 1_000
"""The deepest ``SAVEDC`` nesting followed."""

_HEADER, _EOF, _STRETCHDIBITS, _GDICOMMENT = 1, 14, 81, 70
_SETWINDOWEXTEX, _SETWINDOWORGEX, _SETVIEWPORTEXTEX, _SETVIEWPORTORGEX = 9, 10, 11, 12
_SETMAPMODE, _EXCLUDECLIPRECT, _INTERSECTCLIPRECT = 17, 29, 30
_SCALEVIEWPORTEXTEX, _SCALEWINDOWEXTEX, _SAVEDC, _RESTOREDC = 31, 32, 33, 34
_SETWORLDTRANSFORM, _MODIFYWORLDTRANSFORM, _EXTSELECTCLIPRGN = 35, 36, 75
_STATE = frozenset({
    13, 16, 18, 19, 20, 21, 22, 23, 24, 25, 27, 28, 37, 38, 39, 40, 48, 49, 50, 51, 52, 57, 58,
    82, 95, 98, 99, 100, 101, 111, 112, 113, 115, 119, 120,
})  # fmt: skip
"""Records that set state no bitmap copy reads: brush origin, mapper flags, background mode,
fill mode, binary raster op (lines only), stretch mode, text alignment, color adjustment, text and
background colors, the current position, the meta region, objects (pens, brushes, palettes,
fonts) created, selected and deleted, arc direction, miter limit, color management, layout."""
_SRCCOPY = 0x00CC0020
_MM_TEXT, _MM_ISOTROPIC, _MM_ANISOTROPIC = 1, 7, 8
_METRIC = {2: 0.1, 3: 0.01, 4: 0.254, 5: 0.0254, 6: 25.4 / 1440}
"""Each fixed mapping mode's logical unit in millimeters (y grows upward in all of them)."""


@dataclass(frozen=True, slots=True)
class Unwrapped:
    """The bitmap an EMF wraps, as drawn.

    Attributes:
        png: The part of the bitmap drawn, as a PNG (8-bit RGB), turned the way it is drawn.
        width: Its width in pixels.
        height: Its height in pixels.
        place: Where it is drawn in the metafile's frame: left, top, right and bottom, as
            fractions of the frame's width and height from its left and top edges.
    """

    png: bytes
    width: int
    height: int
    place: tuple[float, float, float, float]


class RefusedError(ValueError):
    """The metafile is not one bitmap this module unwraps; the message says why."""


@dataclass
class _State:
    mode: int = _MM_TEXT
    window_org: tuple[float, float] = (0.0, 0.0)
    window_ext: tuple[float, float] = (1.0, 1.0)
    viewport_org: tuple[float, float] = (0.0, 0.0)
    viewport_ext: tuple[float, float] = (1.0, 1.0)
    world: tuple[float, ...] = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
    clip: tuple[float, float, float, float] | None = None
    """The clip rectangle in device units (left, top, right, bottom), or ``None`` for none."""

    def copy(self) -> _State:
        return _State(self.mode, self.window_org, self.window_ext, self.viewport_org,
                      self.viewport_ext, self.world, self.clip)  # fmt: skip


def unwrap(data: bytes, *, scaled_extents: bool = True) -> Unwrapped:
    """The one bitmap ``data`` (an EMF) draws.

    ``scaled_extents`` follows the records that scale the window's and the viewport's extents
    (``EMR_SCALEWINDOWEXTEX``, ``EMR_SCALEVIEWPORTEXTEX``), as Excel for Windows does; Excel for
    Mac leaves them out (captured on both platforms, ``picture_metafile``).

    Raises:
        RefusedError: ``data`` is not an EMF of one bitmap copied and nothing else drawn.
    """
    try:
        return _unwrap(memoryview(data), scaled_extents)
    except struct.error as error:
        raise RefusedError(f"a record ends early ({error})") from None


def _unwrap(data: memoryview, scaled_extents: bool = True) -> Unwrapped:
    size = len(data)
    if size < 88 or _u32(data, 0) != _HEADER or bytes(data[40:44]) != b" EMF":
        raise RefusedError("not an EMF")
    header = _u32(data, 4)
    if header < 88 or header > size:
        raise RefusedError("a malformed header")
    frame = struct.unpack_from("<4i", data, 24)
    device = struct.unpack_from("<2i", data, 72)
    millimeters = struct.unpack_from("<2i", data, 80)
    if min(*device, *millimeters) <= 0 or frame[2] <= frame[0] or frame[3] <= frame[1]:
        raise RefusedError("a header without a frame or reference device")
    per_mm = (device[0] / millimeters[0], device[1] / millimeters[1])
    """Device pixels a millimeter."""
    state = _State()
    saved: list[_State] = []
    found: tuple[_State, memoryview] | None = None
    at = header
    while True:
        if at + 8 > size:
            raise RefusedError("no end-of-file record")
        kind, length = _u32(data, at), _u32(data, at + 4)
        if length < 8 or length % 4 or at + length > size:
            raise RefusedError(f"a record of {length} bytes at {at}")
        record = data[at : at + length]
        at += length
        if kind == _EOF:
            break
        if kind == _STRETCHDIBITS:
            if found is not None:
                raise RefusedError("it draws more than one bitmap")
            found = (state.copy(), record)
        elif kind == _GDICOMMENT:
            if length >= 16 and bytes(record[12:16]) == b"EMF+":
                raise RefusedError("it holds EMF+ records")
        elif kind in _STATE or (
            not scaled_extents and kind in (_SCALEVIEWPORTEXTEX, _SCALEWINDOWEXTEX)
        ):
            pass
        elif kind == _SAVEDC:
            if len(saved) >= MAX_SAVED:
                raise RefusedError("its saved states nest too deep")
            saved.append(state.copy())
        elif kind == _RESTOREDC:
            back = _i32(record, 8)
            if back >= 0 or -back > len(saved):
                raise RefusedError("it restores a state it never saved")
            state = saved[back]
            del saved[back:]
        else:
            state = _set(state, kind, record, per_mm)
    if found is None:
        raise RefusedError("it draws no bitmap")
    return _bitmap(*found, frame, per_mm)


def _set(state: _State, kind: int, record: memoryview, per_mm: tuple[float, float]) -> _State:
    """``state`` after a record that sets the mapping or the clip; any other record refused."""
    if kind == _SETMAPMODE:
        mode = _u32(record, 8)
        if mode not in (_MM_TEXT, _MM_ISOTROPIC, _MM_ANISOTROPIC, *_METRIC):
            raise RefusedError(f"mapping mode {mode}")
        state.mode = mode
        if mode in _METRIC:
            unit = _METRIC[mode]
            state.window_ext, state.viewport_ext = (1.0, 1.0), (unit * per_mm[0], -unit * per_mm[1])
        elif mode == _MM_TEXT:
            state.window_ext, state.viewport_ext = (1.0, 1.0), (1.0, 1.0)
    elif kind in (_SETWINDOWORGEX, _SETVIEWPORTORGEX):
        point = (float(_i32(record, 8)), float(_i32(record, 12)))
        if kind == _SETWINDOWORGEX:
            state.window_org = point
        else:
            state.viewport_org = point
    elif kind in (_SETWINDOWEXTEX, _SETVIEWPORTEXTEX, _SCALEWINDOWEXTEX, _SCALEVIEWPORTEXTEX):
        if state.mode not in (_MM_ISOTROPIC, _MM_ANISOTROPIC):
            return state  # the extents of the other modes are fixed
        window = kind in (_SETWINDOWEXTEX, _SCALEWINDOWEXTEX)
        if kind in (_SETWINDOWEXTEX, _SETVIEWPORTEXTEX):
            ext = (float(_i32(record, 8)), float(_i32(record, 12)))
        else:
            x_num, x_den, y_num, y_den = struct.unpack_from("<4i", record, 8)
            if x_den == 0 or y_den == 0:
                raise RefusedError("an extent scaled by a zero denominator")
            old = state.window_ext if window else state.viewport_ext
            ext = (old[0] * x_num / x_den, old[1] * y_num / y_den)
        if ext[0] == 0 or ext[1] == 0:
            raise RefusedError("an extent of zero")
        if window:
            state.window_ext = ext
        else:
            state.viewport_ext = ext
    elif kind in (_SETWORLDTRANSFORM, _MODIFYWORLDTRANSFORM):
        given = struct.unpack_from("<6f", record, 8)
        if not all(math.isfinite(v) for v in given):
            raise RefusedError("a world transform that is not finite")
        how = 4 if kind == _SETWORLDTRANSFORM else _u32(record, 32)
        if how == 1:
            state.world = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
        elif how == 2:
            state.world = _times(given, state.world)
        elif how == 3:
            state.world = _times(state.world, given)
        elif how == 4:
            state.world = given
        else:
            raise RefusedError(f"world transform mode {how}")
    elif kind == _INTERSECTCLIPRECT:
        state.clip = _meet(state.clip, _device_rect(state, struct.unpack_from("<4i", record, 8)))
    elif kind == _EXTSELECTCLIPRGN:
        state.clip = _region(state.clip, record)
    elif kind == _EXCLUDECLIPRECT:
        raise RefusedError("a clip rectangle excluded")
    else:
        raise RefusedError(f"it draws with record type {kind}")
    return state


def _times(a: tuple[float, ...], b: tuple[float, ...]) -> tuple[float, ...]:
    """The transform ``a`` then ``b`` (rows ``x' = x m11 + y m21 + dx``, as GDI's XFORM)."""
    a11, a12, a21, a22, ax, ay = a
    b11, b12, b21, b22, bx, by = b
    return (a11 * b11 + a12 * b21, a11 * b12 + a12 * b22, a21 * b11 + a22 * b21,
            a21 * b12 + a22 * b22, ax * b11 + ay * b21 + bx, ax * b12 + ay * b22 + by)  # fmt: skip


def _scale(state: _State) -> tuple[float, float]:
    sx = state.viewport_ext[0] / state.window_ext[0]
    sy = state.viewport_ext[1] / state.window_ext[1]
    if state.mode == _MM_ISOTROPIC:
        least = min(abs(sx), abs(sy))
        sx, sy = math.copysign(least, sx), math.copysign(least, sy)
    return sx, sy


def _device(state: _State, x: float, y: float) -> tuple[float, float]:
    """A logical point in device units: the world transform, then the page's mapping."""
    m11, m12, m21, m22, dx, dy = state.world
    px, py = x * m11 + y * m21 + dx, x * m12 + y * m22 + dy
    sx, sy = _scale(state)
    return (state.viewport_org[0] + (px - state.window_org[0]) * sx,
            state.viewport_org[1] + (py - state.window_org[1]) * sy)  # fmt: skip


def _device_rect(state: _State, rect: tuple[int, ...]) -> tuple[float, float, float, float]:
    if state.world[1] or state.world[2]:
        raise RefusedError("a clip rectangle turned by the world transform")
    x0, y0 = _device(state, rect[0], rect[1])
    x1, y1 = _device(state, rect[2], rect[3])
    return min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)


def _meet(
    clip: tuple[float, float, float, float] | None, rect: tuple[float, float, float, float]
) -> tuple[float, float, float, float]:
    if clip is None:
        return rect
    return (
        max(clip[0], rect[0]),
        max(clip[1], rect[1]),
        min(clip[2], rect[2]),
        min(clip[3], rect[3]),
    )


def _region(
    clip: tuple[float, float, float, float] | None, record: memoryview
) -> tuple[float, float, float, float] | None:
    """The clip after ``EMR_EXTSELECTCLIPRGN``: a region of one rectangle, in device units."""
    size, mode = _u32(record, 8), _u32(record, 12)
    if size == 0:
        if mode != 5:  # RGN_COPY of no region: the default clip, none
            raise RefusedError(f"clip region mode {mode} without a region")
        return None
    if size < 48 or 16 + size > len(record):
        raise RefusedError("a malformed clip region")
    count = _u32(record, 24)
    if count != 1:
        raise RefusedError(f"a clip region of {count} rectangles")
    rect = tuple(float(v) for v in struct.unpack_from("<4i", record, 48))
    if mode == 5:
        return rect  # type: ignore[return-value]
    if mode == 1:
        return _meet(clip, rect)  # type: ignore[arg-type]
    raise RefusedError(f"clip region mode {mode}")


def _bitmap(
    state: _State,
    record: memoryview,
    frame: tuple[int, ...],
    per_mm: tuple[float, float],
) -> Unwrapped:
    """The bitmap ``record`` (``EMR_STRETCHDIBITS``) copies, where it lies in the frame."""
    (x_dest, y_dest, x_src, y_src, cx_src, cy_src, off_bmi, cb_bmi, off_bits, cb_bits, usage, rop,
     cx_dest, cy_dest) = struct.unpack_from("<6i4I2I2i", record, 24)  # fmt: skip
    if rop != _SRCCOPY:
        raise RefusedError(f"raster operation {rop:#x}")
    if usage != 0:
        raise RefusedError("palette indices for colors")
    if state.world[1] or state.world[2]:
        raise RefusedError("a bitmap turned by the world transform")
    length = len(record)
    if off_bmi < 80 or cb_bmi < 12 or off_bmi + cb_bmi > length or off_bits + cb_bits > length:
        raise RefusedError("a bitmap outside its record")
    info = record[off_bmi : off_bmi + cb_bmi]
    bits = record[off_bits : off_bits + cb_bits]
    width, height, rows, top_down = _decode(info, bits)
    if cx_src <= 0 or cy_src <= 0 or x_src < 0 or y_src < 0:
        raise RefusedError("an empty source rectangle")
    if x_src + cx_src > width or y_src + cy_src > height:
        raise RefusedError("a source rectangle outside the bitmap")
    if cx_dest == 0 or cy_dest == 0:
        raise RefusedError("an empty destination")
    # The source rectangle, rows top first (y_src counts from a bottom-up bitmap's bottom row).
    top = y_src if top_down else height - y_src - cy_src
    rows = [r[x_src * 3 : (x_src + cx_src) * 3] for r in rows[top : top + cy_src]]
    left_x, top_y = _device(state, x_dest, y_dest)
    right_x, bottom_y = _device(state, x_dest + cx_dest, y_dest + cy_dest)
    if right_x < left_x:
        rows = [_mirror(r) for r in rows]
        left_x, right_x = right_x, left_x
    if bottom_y < top_y:
        rows.reverse()
        top_y, bottom_y = bottom_y, top_y
    # The frame in device units; what is drawn outside it is not shown.
    fx0, fy0 = frame[0] / 100 * per_mm[0], frame[1] / 100 * per_mm[1]
    fx1, fy1 = frame[2] / 100 * per_mm[0], frame[3] / 100 * per_mm[1]
    seen = (
        _meet((fx0, fy0, fx1, fy1), state.clip) if state.clip is not None else (fx0, fy0, fx1, fy1)
    )
    shown = _meet(seen, (left_x, top_y, right_x, bottom_y))
    if shown[2] <= shown[0] or shown[3] <= shown[1]:
        raise RefusedError("its bitmap is clipped away")
    # The part shown, cut at whole pixels of the bitmap.
    kx, ky = cx_src / (right_x - left_x), cy_src / (bottom_y - top_y)
    c0 = max(0, min(cx_src - 1, math.floor((shown[0] - left_x) * kx + 0.5)))
    c1 = max(c0 + 1, min(cx_src, math.floor((shown[2] - left_x) * kx + 0.5)))
    r0 = max(0, min(cy_src - 1, math.floor((shown[1] - top_y) * ky + 0.5)))
    r1 = max(r0 + 1, min(cy_src, math.floor((shown[3] - top_y) * ky + 0.5)))
    rows = [r[c0 * 3 : c1 * 3] for r in rows[r0:r1]]
    fw, fh = fx1 - fx0, fy1 - fy0
    place = (
        (left_x + c0 / kx - fx0) / fw,
        (top_y + r0 / ky - fy0) / fh,
        (left_x + c1 / kx - fx0) / fw,
        (top_y + r1 / ky - fy0) / fh,
    )
    return Unwrapped(_png(c1 - c0, rows), c1 - c0, r1 - r0, place)


def _mirror(row: bytes) -> bytes:
    pixels = [row[k : k + 3] for k in range(0, len(row), 3)]
    return b"".join(reversed(pixels))


def _decode(info: memoryview, bits: memoryview) -> tuple[int, int, list[bytes], bool]:
    """A DIB's width, height, rows of 8-bit RGB (top row first), and whether it is top-down."""
    size = _u32(info, 0)
    if size == 12:
        width, height, _planes, depth = struct.unpack_from("<4H", info, 4)
        compression, used, entry = 0, 0, 3
    elif 40 <= size <= len(info):
        width, height, _planes, depth, compression = struct.unpack_from("<iiHHI", info, 4)
        used, entry = _u32(info, 32), 4
    else:
        raise RefusedError(f"a bitmap header of {size} bytes")
    top_down = height < 0
    height = abs(height)
    if width <= 0 or height <= 0 or width * height > MAX_PIXELS:
        raise RefusedError(f"a bitmap of {width} by {height} pixels")
    palette = b""
    if depth <= 8:
        count = used or (1 << depth)
        if count > 256 or size + count * entry > len(info):
            raise RefusedError("a palette outside the bitmap's header")
        table = info[size : size + count * entry]
        palette = b"".join(bytes((table[k * entry + 2], table[k * entry + 1], table[k * entry]))
                           for k in range(count))  # fmt: skip
        palette += b"\0\0\0" * (256 - count)
    elif used and size + used * entry > len(info):
        raise RefusedError("a color table outside the bitmap's header")
    if compression in (1, 2):
        if (compression, depth) not in ((1, 8), (2, 4)):
            raise RefusedError(f"run-length compression {compression} at {depth} bits")
        indices = _runs(bits, width, height, depth)
        rows = [_indexed(indices[y * width : (y + 1) * width], palette) for y in range(height)]
    elif compression == 0 or (compression == 3 and depth in (16, 32)):
        masks = None
        if compression == 3:  # the red, green and blue masks follow the first 40 bytes
            if len(info) < 52:
                raise RefusedError("bit masks outside the bitmap's header")
            masks = struct.unpack_from("<3I", info, 40)
        stride = ((width * depth + 31) // 32) * 4
        if len(bits) < stride * height:
            raise RefusedError("fewer bitmap bytes than its size needs")
        rows = [_row(bytes(bits[y * stride : y * stride + stride]), width, depth, palette, masks)
                for y in range(height)]  # fmt: skip
    else:
        raise RefusedError(f"bitmap compression {compression}")
    if not top_down:
        rows.reverse()
    return width, height, rows, top_down


_NIBBLES = [bytes((b >> 4, b & 15)) for b in range(256)]
_BITS = [bytes((b >> (7 - k)) & 1 for k in range(8)) for b in range(256)]


def _indexed(indices: bytes, palette: bytes) -> bytes:
    """Palette indices as RGB."""
    out = bytearray(len(indices) * 3)
    for channel in range(3):
        out[channel::3] = indices.translate(palette[channel::3])
    return bytes(out)


def _row(
    raw: bytes,
    width: int,
    depth: int,
    palette: bytes,
    masks: tuple[int, int, int] | None,
) -> bytes:
    out = bytearray(width * 3)
    if depth == 24:
        out[0::3], out[1::3], out[2::3] = (
            raw[2 : width * 3 : 3],
            raw[1 : width * 3 : 3],
            raw[0 : width * 3 : 3],
        )
        return bytes(out)
    if depth == 32 and masks in (None, (0xFF0000, 0xFF00, 0xFF)):
        out[0::3], out[1::3], out[2::3] = (
            raw[2 : width * 4 : 4],
            raw[1 : width * 4 : 4],
            raw[0 : width * 4 : 4],
        )
        return bytes(out)
    if depth == 8:
        return _indexed(raw[:width], palette)
    if depth == 4:
        return _indexed(b"".join(_NIBBLES[b] for b in raw[: (width + 1) // 2])[:width], palette)
    if depth == 1:
        return _indexed(b"".join(_BITS[b] for b in raw[: (width + 7) // 8])[:width], palette)
    if depth in (16, 32):
        red, green, blue = masks or (0x7C00, 0x3E0, 0x1F)
        step = depth // 8
        for x in range(width):
            value = int.from_bytes(raw[x * step : x * step + step], "little")
            out[x * 3 : x * 3 + 3] = bytes(_channel(value, m) for m in (red, green, blue))
        return bytes(out)
    raise RefusedError(f"{depth} bits a pixel")


def _channel(value: int, mask: int) -> int:
    """A channel of ``value`` under ``mask``, scaled to 0-255."""
    if mask == 0:
        return 0
    shift = (mask & -mask).bit_length() - 1
    top = mask >> shift
    return ((value & mask) >> shift) * 255 // top


def _runs(data: memoryview, width: int, height: int, depth: int) -> bytes:
    """RLE8 or RLE4 indices, bottom row first, ``width`` by ``height`` (pixels never set: 0)."""
    out = bytearray(width * height)
    x = y = i = 0
    end = len(data)
    while i + 1 < end and y < height:
        count, value = data[i], data[i + 1]
        i += 2
        if count:  # a run of one index (RLE4: two alternating)
            stop = min(x + count, width)
            if stop > x:
                if depth == 8:
                    out[y * width + x : y * width + stop] = bytes((value,)) * (stop - x)
                else:
                    pair = bytes((value >> 4, value & 15)) * ((stop - x + 1) // 2)
                    out[y * width + x : y * width + stop] = pair[: stop - x]
            x += count
        elif value == 0:  # end of line
            x, y = 0, y + 1
        elif value == 1:  # end of bitmap
            break
        elif value == 2:  # delta
            if i + 1 >= end:
                break
            x, y = x + data[i], y + data[i + 1]
            i += 2
        else:  # absolute: ``value`` indices follow, padded to a word
            taken = value if depth == 8 else (value + 1) // 2
            chunk = bytes(data[i : i + taken])
            if depth == 4:
                chunk = b"".join(_NIBBLES[b] for b in chunk)[:value]
            stop = min(x + len(chunk), width)
            if stop > x and y < height:
                out[y * width + x : y * width + stop] = chunk[: stop - x]
            x += value
            i += taken + (taken & 1)
    return bytes(out)


def _png(width: int, rows: list[bytes]) -> bytes:
    """Rows of 8-bit RGB as a PNG."""
    raw = b"".join(b"\0" + row for row in rows)
    head = struct.pack(">IIBBBBB", width, len(rows), 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", head) + _chunk(b"IDAT", zlib.compress(raw, 6))
            + _chunk(b"IEND", b""))  # fmt: skip


def _chunk(kind: bytes, data: bytes) -> bytes:
    return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))


def _u32(data: memoryview, at: int) -> int:
    return int(struct.unpack_from("<I", data, at)[0])


def _i32(data: memoryview, at: int) -> int:
    return int(struct.unpack_from("<i", data, at)[0])
