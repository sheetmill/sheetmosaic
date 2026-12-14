"""The bitmap an EMF wraps (``_metafile``): decoded, placed in the frame, or refused by reason."""

import contextlib
import random
import struct
import zlib

import pytest

from sheetmosaic import _metafile
from sheetmosaic._metafile import RefusedError, unwrap
from tests.watchdog import bounded

RED, GREEN, BLUE, GOLD = (255, 0, 0), (0, 160, 0), (0, 0, 255), (255, 192, 0)
QUADRANTS = (RED, GREEN, BLUE, GOLD)


def _color(x, y, w, h, colors):
    if len(colors) == 2:
        return colors[x >= w // 2]
    return colors[(2 if y >= h // 2 else 0) + (1 if x >= w // 2 else 0)]


def dib(w, h, depth=24, rle=False, colors=QUADRANTS, top_down=False):
    """A DIB's header (and palette) and bits of four quadrants (two halves at 1 bit)."""
    palette = list(dict.fromkeys(colors))
    rows = []
    for y in range(h) if top_down else reversed(range(h)):
        pixels = [_color(x, y, w, h, colors) for x in range(w)]
        if depth == 24:
            row = b"".join(bytes(reversed(p)) for p in pixels)
        elif depth == 32:
            row = b"".join(bytes((*reversed(p), 0)) for p in pixels)
        elif depth == 16:
            row = b"".join(
                struct.pack("<H", (p[0] >> 3) << 10 | (p[1] >> 3) << 5 | p[2] >> 3) for p in pixels
            )
        elif depth == 8:
            row = bytes(palette.index(p) for p in pixels)
        elif depth == 4:
            n = [palette.index(p) for p in pixels] + [0]
            row = bytes(n[i] << 4 | n[i + 1] for i in range(0, w, 2))
        else:
            b = [palette.index(p) for p in pixels] + [0] * 7
            row = bytes(sum(b[i + k] << (7 - k) for k in range(8)) for i in range(0, w, 8))
        rows.append(row)
    if rle:
        data = bytearray()
        for row in rows:
            k = 0
            while k < len(row):
                n = 1
                while k + n < len(row) and row[k + n] == row[k] and n < 255:
                    n += 1
                data += bytes((n, row[k]))
                k += n
            data += b"\0\0"
        bits = bytes(data + b"\0\1")
    else:
        stride = (w * depth + 31) // 32 * 4
        bits = b"".join(r + b"\0" * (stride - len(r)) for r in rows)
    table = b"".join(bytes((*reversed(c), 0)) for c in palette) if depth <= 8 else b""
    info = struct.pack("<IiiHHIIiiII", 40, w, -h if top_down else h, 1, depth, 1 if rle else 0,
                       len(bits), 0, 0, len(palette) if depth <= 8 else 0, 0)  # fmt: skip
    return info + table, bits


def record(kind, body=b""):
    body += b"\0" * (-len(body) % 4)
    return struct.pack("<II", kind, 8 + len(body)) + body


def blit(dest=(0, 0, 40, 20), source=None, size=(40, 20), rop=0x00CC0020, **fields):
    info, bits = dib(*size, **fields)
    x, y, cx, cy = dest
    sx, sy, scx, scy = source or (0, 0, *size)
    fields = (
        struct.pack("<4i", 0, 0, 0, 0)
        + struct.pack("<6i", x, y, sx, sy, scx, scy)
        + struct.pack("<4I", 80, len(info), 80 + len(info), len(bits))
        + struct.pack("<II", 0, rop)
        + struct.pack("<ii", cx, cy)
    )
    return record(81, fields + info + bits)


def emf(*records, frame=(0, 0, 40, 20)):
    """An EMF on a reference device of 100 pixels an inch (``frame`` in its pixels)."""
    body = b"".join(records) + record(14, struct.pack("<III", 0, 16, 20))
    hundredths = tuple(round(v * 25.4) for v in frame)
    header = (
        struct.pack("<II", 1, 88)
        + struct.pack("<4i", *frame)
        + struct.pack("<4i", *hundredths)
        + struct.pack("<IIIIHHIII", 0x464D4520, 0x10000, 88 + len(body), 3, 1, 0, 0, 0, 0)
        + struct.pack("<4i", 1000, 1000, 254, 254)
    )
    return header + body


def pixels(png):
    """A PNG's (width, height, rows of RGB tuples), from its one IDAT."""
    width, height = struct.unpack(">II", png[16:24])
    at, data = 8, b""
    while at < len(png):
        (n,) = struct.unpack(">I", png[at : at + 4])
        if png[at + 4 : at + 8] == b"IDAT":
            data += png[at + 8 : at + 8 + n]
        at += 12 + n
    raw = zlib.decompress(data)
    stride = width * 3 + 1
    rows = [[tuple(raw[y * stride + 1 + 3 * x : y * stride + 4 + 3 * x]) for x in range(width)]
            for y in range(height)]  # fmt: skip
    return width, height, rows


def corners(png):
    _, _, rows = pixels(png)
    return rows[0][0], rows[0][-1], rows[-1][0], rows[-1][-1]


@pytest.mark.parametrize(
    "fields",
    [
        {},
        {"depth": 32},
        {"depth": 16},
        {"depth": 8},
        {"depth": 4},
        {"depth": 8, "rle": True},
        {"top_down": True},
    ],
)
def test_each_bitmap_form_decodes_to_its_quadrants(fields):
    found = unwrap(emf(blit(**fields)))
    assert (found.width, found.height, found.place) == (40, 20, (0.0, 0.0, 1.0, 1.0))
    expected = QUADRANTS
    if fields.get("depth") == 16:  # five bits a channel, scaled back to 255
        expected = tuple(tuple((v >> 3) * 255 // 31 for v in c) for c in QUADRANTS)
    assert corners(found.png) == expected


def test_one_bit_has_two_colors():
    found = unwrap(emf(blit(depth=1, colors=(RED, BLUE))))
    assert corners(found.png) == (RED, BLUE, RED, BLUE)


def test_the_bitmap_lies_where_its_destination_lies_in_the_frame():
    assert unwrap(emf(blit(dest=(10, 5, 20, 10)))).place == (0.25, 0.25, 0.75, 0.75)
    assert unwrap(emf(blit(dest=(0, 0, 40, 20)), frame=(0, 0, 80, 40))).place == (0, 0, 0.5, 0.5)


def test_what_lies_past_the_frame_is_cut_at_whole_pixels():
    found = unwrap(emf(blit(dest=(0, 0, 80, 20))))  # twice the frame's width: half shown
    assert (found.width, found.height, found.place) == (20, 20, (0.0, 0.0, 1.0, 1.0))
    assert corners(found.png) == (RED, RED, BLUE, BLUE)


def test_a_clip_rectangle_and_a_clip_region_cut_the_bitmap():
    clip = record(30, struct.pack("<4i", 0, 0, 20, 20))
    found = unwrap(emf(clip, blit()))
    assert (found.width, found.place) == (20, (0.0, 0.0, 0.5, 1.0))
    rect = struct.pack("<4i", 0, 0, 40, 10)
    region = record(75, struct.pack("<II", 48, 5) + struct.pack("<4I", 32, 1, 1, 16) + rect + rect)
    found = unwrap(emf(region, blit()))
    assert (found.height, found.place) == (10, (0.0, 0.0, 1.0, 0.5))
    assert corners(found.png) == (RED, GREEN, RED, GREEN)


def test_a_source_rectangle_and_a_negative_width_choose_and_mirror():
    found = unwrap(emf(blit(source=(20, 0, 20, 20))))
    assert corners(found.png) == (GREEN, GREEN, GOLD, GOLD)
    found = unwrap(emf(blit(dest=(40, 0, -40, 20))))
    assert (corners(found.png), found.place) == ((GREEN, RED, GOLD, BLUE), (0.0, 0.0, 1.0, 1.0))


def test_the_mapping_most_files_use_places_it_as_the_device_does():
    state = [
        record(33),
        record(17, struct.pack("<I", 8)),  # MM_ANISOTROPIC
        record(9, struct.pack("<ii", 1440, 1440)),
        record(11, struct.pack("<ii", 50, 50)),
        record(31, struct.pack("<4i", 2, 1, 2, 1)),  # the viewport doubled: 100 a 1440
        record(70, struct.pack("<I", 12) + b"GDIC" + struct.pack("<I", 0x80000001)),
    ]
    found = unwrap(emf(*state, blit(dest=(144, 72, 288, 144)), record(34, struct.pack("<i", -1))))
    assert found.place == (0.25, 0.25, 0.75, 0.75)
    metric = record(17, struct.pack("<I", 3))  # MM_HIMETRIC: y grows upward
    found = unwrap(emf(metric, blit(dest=(0, 0, 1016, -508))))
    assert found.place == (0.0, 0.0, 1.0, 1.0)


@pytest.mark.parametrize(
    ("data", "reason"),
    [
        (b"\0" * 100, "not an EMF"),
        (emf(record(43, struct.pack("<4i", 0, 0, 4, 4)), blit()), "record type 43"),
        (emf(blit(), blit()), "more than one bitmap"),
        (emf(blit(rop=0x00EE0086)), "raster operation"),
        (emf(record(70, struct.pack("<I", 8) + b"EMF+" + b"\0" * 4), blit()), "EMF+"),
        (emf(record(34, struct.pack("<i", -1)), blit()), "never saved"),
        (emf(), "no bitmap"),
        (emf(blit())[:-20], "no end-of-file"),
        (emf(record(29, struct.pack("<4i", 0, 0, 1, 1)), blit()), "excluded"),
        (emf(record(17, struct.pack("<I", 9)), blit()), "mapping mode 9"),
        (emf(blit(dest=(0, 0, 0, 20))), "empty destination"),
        (emf(blit(source=(30, 0, 20, 20))), "outside the bitmap"),
        (emf(record(30, struct.pack("<4i", 50, 0, 60, 20)), blit()), "clipped away"),
    ],
)
def test_anything_but_one_bitmap_is_refused_with_its_reason(data, reason):
    with pytest.raises(RefusedError, match=reason):
        unwrap(data)


def _patched(data, at, value, fmt="<I"):
    out = bytearray(data)
    struct.pack_into(fmt, out, at, value)
    return bytes(out)


def test_a_record_longer_than_what_is_left_is_refused():
    data = emf(blit())
    with pytest.raises(RefusedError, match="a record of"):
        unwrap(_patched(data, 92, len(data)))  # the bitmap record's size


def test_a_bitmap_outside_its_record_is_refused():
    data = emf(blit())
    with pytest.raises(RefusedError, match="outside its record"):
        unwrap(_patched(data, 88 + 60, 1 << 30))  # cbBitsSrc


@bounded
def test_a_bitmap_too_large_is_refused_before_it_is_decoded():
    data = emf(blit())
    found = _patched(_patched(data, 88 + 80 + 4, 100_000, "<i"), 88 + 80 + 8, 100_000, "<i")
    with pytest.raises(RefusedError, match="100000 by 100000"):
        unwrap(found)


@bounded
def test_a_run_length_bitmap_claiming_many_pixels_is_refused():
    data = emf(blit(depth=8, rle=True))
    found = _patched(_patched(data, 88 + 80 + 4, 4_001, "<i"), 88 + 80 + 8, 4_000, "<i")
    with pytest.raises(RefusedError, match="4001 by 4000"):
        unwrap(found)


def test_saved_states_nest_only_so_deep():
    with pytest.raises(RefusedError, match="nest too deep"):
        unwrap(emf(*[record(33)] * (_metafile.MAX_SAVED + 1), blit()))


def test_a_palette_or_bits_past_the_header_are_refused():
    data = emf(blit(depth=8))
    with pytest.raises(RefusedError, match="palette outside"):
        unwrap(_patched(data, 88 + 80 + 32, 200))  # biClrUsed past the header's bytes
    with pytest.raises(RefusedError, match="fewer bitmap bytes"):
        unwrap(_patched(data, 88 + 80 + 8, 21, "<i"))  # a row more than the bits hold


def test_scaled_extents_of_zero_are_refused():
    aniso = record(17, struct.pack("<I", 8))
    with pytest.raises(RefusedError, match="zero denominator"):
        unwrap(emf(aniso, record(31, struct.pack("<4i", 1, 0, 1, 1)), blit()))
    with pytest.raises(RefusedError, match="extent of zero"):
        unwrap(emf(aniso, record(9, struct.pack("<ii", 0, 10)), blit()))


@bounded(seconds=300)
def test_mutated_metafiles_are_refused_or_unwrapped_never_raised():
    rng = random.Random(20261213)
    forms = [
        emf(blit()),
        emf(blit(depth=8, rle=True)),
        emf(blit(depth=4)),
        emf(blit(depth=1, colors=(RED, BLUE))),
    ]
    for _ in range(3000):
        data = bytearray(rng.choice(forms))
        for _ in range(rng.randint(1, 4)):
            at = rng.randrange(len(data))
            if rng.random() < 0.5:
                data[at] = rng.randrange(256)
            else:
                at -= at % 4
                value = rng.choice(
                    (0, 1, 0x7FFFFFFF, 0xFFFFFFFF, 0x80000000, rng.randrange(1 << 32))
                )
                struct.pack_into("<I", data, min(at, len(data) - 4), value)
        if rng.random() < 0.1:
            data = data[: rng.randrange(len(data))]
        with contextlib.suppress(RefusedError):
            unwrap(bytes(data))


def test_a_header_longer_than_the_file_is_refused():
    data = emf(blit())
    with pytest.raises(RefusedError, match="malformed header"):
        unwrap(_patched(data, 4, len(data) + 4))
