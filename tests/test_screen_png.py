"""The screen captures' PNG reader undoes each of PNG's five row filters exactly."""

from __future__ import annotations

import random
import struct
import zlib

import pytest
from capture.screen import png


def _predictor(kind: int, a: int, b: int, c: int) -> int:
    """PNG's predictor of a byte from the one to its left (a), above (b) and above left (c)."""
    if kind == 0:
        return 0
    if kind == 1:
        return a
    if kind == 2:
        return b
    if kind == 3:
        return (a + b) >> 1
    p = a + b - c
    pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    return b if pb <= pc else c


def _encoded(rows: list[bytes], kinds: list[int], width: int, channels: int) -> bytes:
    """A PNG of ``rows``, each row filtered with its kind, as the specification writes it."""
    raw = bytearray()
    prev = bytes(width * channels)
    for row, kind in zip(rows, kinds, strict=True):
        raw.append(kind)
        for x, byte in enumerate(row):
            a = row[x - channels] if x >= channels else 0
            c = prev[x - channels] if x >= channels else 0
            raw.append((byte - _predictor(kind, a, prev[x], c)) & 255)
        prev = row

    def chunk(name: bytes, body: bytes) -> bytes:
        crc = struct.pack(">I", zlib.crc32(name + body))
        return struct.pack(">I", len(body)) + name + body + crc

    color = 2 if channels == 3 else 6
    header = struct.pack(">IIBBBBB", width, len(rows), 8, color, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", header)
        + chunk(b"IDAT", zlib.compress(bytes(raw)))
        + chunk(b"IEND", b"")
    )


@pytest.mark.parametrize("channels", [3, 4])
@pytest.mark.parametrize("kind", [0, 1, 2, 3, 4, None], ids=lambda k: f"filter {k}")
def test_each_filter_is_undone_exactly(tmp_path, channels, kind):
    # Random bytes and runs of 0 and 255 (the sums that wrap), widths from one pixel up.
    rng = random.Random(f"{channels} {kind}")
    for trial in range(40):
        width, height = rng.randint(1, 70), rng.randint(1, 9)
        rows = [
            bytes(rng.choice((0, 255, rng.randrange(256))) for _ in range(width * channels))
            for _ in range(height)
        ]
        kinds = [rng.randrange(5) if kind is None else kind for _ in rows]
        path = tmp_path / f"{trial}.png"
        path.write_bytes(_encoded(rows, kinds, width, channels))
        image = png.read(path)
        assert (image.width, image.height, image.channels) == (width, height, channels)
        assert image.rows == rows, (trial, kinds)
