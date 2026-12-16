"""Capture how Excel draws an EMF that wraps one bitmap, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.picture_metafile run
    uv run --group capture python -m capture.picture_metafile read      # the saved captures again
    uv run --group capture python -m capture.picture_metafile build PATH  # the workbook only

ARCHITECTURE.md §4.22. As ``picture_content``: one sheet at zoom 100, each case in a region of 4
columns by 7 rows, its picture a one-cell anchor of 72 by 36 pt one column and two rows in. Each
EMF (written here, ``emf``) holds one ``EMR_STRETCHDIBITS`` of a bitmap of four colored quadrants
(``capture/drawing.py``'s ``QUADRANTS``, 40 by 20 pixels unless a case says otherwise) on a
reference device of 100 pixels an inch, so that its frame of 40 by 20 device pixels is 1016 by 508
hundredths of a millimeter. Groups:

- ``formats``: the same picture as a PNG; then EMFs of it as a DIB of 24, 8, 4 and 1 bits (two
  colors) and RLE8;
- ``place``: a DIB of 32 bits; the bitmap in the frame's top-left quarter; in its middle half;
  the header's bounds unlike its frame; the bitmap past the frame's right edge by half; mirrored
  (a negative destination width);
- ``clip``: a clip rectangle (``EMR_INTERSECTCLIPRECT``) leaving its left half; a clip region
  (``EMR_EXTSELECTCLIPRGN``) leaving its top half; a source rectangle of the bitmap's right
  half; a bitmap of 80 by 40 drawn into the frame (shrunk); one of 20 by 10 (stretched); and the
  mapping of most such files (``MM_ANISOTROPIC``, a window of 1440 a device inch, a scaled
  viewport, saved and restored states, a comment of the metafile's WMF copy);
- ``mapping`` and ``mapping more``: the plain EMF with one mapping step each (``STEPS``): the
  anisotropic and isotropic modes, the viewport's and the window's extents scaled, a fixed
  metric mode, a world transform, the window's and the viewport's origins, a saved state, a
  comment, and the viewport scaled inside a saved state and halved.

Measured as ``picture_content`` measures (each color's bounding box, centroid and pixels within
40 of it, and the ``ink`` that is neither paper nor gridline). ``read`` writes
``tests/captures/picture_metafile.tsv``. The Windows job group ``picture_metafile`` captures the
same window.
"""

from __future__ import annotations

import struct
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import QUADRANTS, Pic, add_pictures, png
from capture.picture_content import COLUMNS, _at, measure_regions
from capture.picture_content import Case as _Case

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "picture_metafile"
OUTPUT = ROOT / "tests" / "captures" / "picture_metafile.tsv"
ZOOMS = (100,)
MARKERS = ("B1", "AA44")
COLUMN_PT, ROW_PT = 48.0, 15.0
MIDDLE_PT = (48.0 + 53.0) / 2
DEVICE = (1000, 1000)
MILLIMETERS = (254, 254)
"""The reference device: 100 pixels an inch, so a device pixel is 0.254 mm."""
TWO = ((255, 0, 0), (0, 0, 255))
"""The 1-bit bitmap's two colors: red in the left half, blue in the right."""
EMF = "image/x-emf"


@dataclass(frozen=True)
class Metafile:
    """An EMF of one bitmap: what is changed from the plain one.

    Attributes:
        depth: Bits a pixel of the DIB: 1, 4, 8, 24 or 32 (``rle``: 8 with RLE8).
        rle: Run-length encoded (RLE8).
        size: The bitmap's width and height in pixels.
        dest: The destination rectangle in device pixels (x, y, width, height); a negative width
            mirrors it.
        frame: The frame in device pixels (left, top, right, bottom), written in hundredths of a
            millimeter.
        bounds: The header's bounds in device pixels, or ``None`` for the frame's.
        clip: An ``EMR_INTERSECTCLIPRECT`` in device pixels, or ``None``.
        region: An ``EMR_EXTSELECTCLIPRGN`` of one rectangle in device pixels, or ``None``.
        source: The source rectangle (x, y from the bitmap's bottom row, width, height), or
            ``None`` for the whole bitmap.
        mapped: Written in ``MM_ANISOTROPIC`` with a window of 1440 logical units a device inch
            (and a viewport scaled to match, saved states and a comment), as most such files are.
        step: One mapping record (or two) of ``STEPS`` written before the bitmap, its
            destination in the logical units they set; ``None`` for none.
        colors: The bitmap's colors (four quadrants, or two halves at 1 bit).
    """

    depth: int = 24
    rle: bool = False
    size: tuple[int, int] = (40, 20)
    dest: tuple[int, int, int, int] = (0, 0, 40, 20)
    frame: tuple[int, int, int, int] = (0, 0, 40, 20)
    bounds: tuple[int, int, int, int] | None = None
    clip: tuple[int, int, int, int] | None = None
    region: tuple[int, int, int, int] | None = None
    source: tuple[int, int, int, int] | None = None
    mapped: bool = False
    step: str | None = None
    colors: tuple[tuple[int, int, int], ...] = QUADRANTS


def _color(colors: tuple[tuple[int, int, int], ...], x: int, y: int, w: int, h: int) -> tuple:
    if len(colors) == 2:
        return colors[x >= w // 2]
    return colors[(2 if y >= h // 2 else 0) + (1 if x >= w // 2 else 0)]


def _dib(m: Metafile) -> tuple[bytes, bytes]:
    """The bitmap's header (with its palette) and bits, bottom row first."""
    w, h = m.size
    palette = list(dict.fromkeys(m.colors))
    index = {c: k for k, c in enumerate(palette)}
    rows = []
    for y in reversed(range(h)):
        pixels = [_color(m.colors, x, y, w, h) for x in range(w)]
        if m.depth == 24:
            row = b"".join(bytes(reversed(p)) for p in pixels)
        elif m.depth == 32:
            row = b"".join(bytes((*reversed(p), 0)) for p in pixels)
        elif m.depth == 8:
            row = bytes(index[p] for p in pixels)
        elif m.depth == 4:
            nibbles = [index[p] for p in pixels] + [0]
            row = bytes(nibbles[i] << 4 | nibbles[i + 1] for i in range(0, w, 2))
        else:  # 1 bit
            bits = [index[p] for p in pixels] + [0] * 7
            row = bytes(sum(bits[i + k] << (7 - k) for k in range(8)) for i in range(0, w, 8))
        rows.append(row)
    if m.rle:  # RLE8: each row as runs of one index, then an end of line; an end of bitmap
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
        data += b"\0\1"
        bits = bytes(data)
    else:
        stride = (w * m.depth + 31) // 32 * 4
        bits = b"".join(r + b"\0" * (stride - len(r)) for r in rows)
    table = b"".join(bytes((*reversed(c), 0)) for c in palette) if m.depth <= 8 else b""
    compression = 1 if m.rle else 0
    used = len(palette) if m.depth <= 8 else 0
    info = struct.pack("<IiiHHIIiiII", 40, w, h, 1, m.depth, compression, len(bits), 3937, 3937,
                       used, 0)  # fmt: skip
    return info + table, bits


def _record(kind: int, body: bytes) -> bytes:
    body += b"\0" * (-len(body) % 4)
    return struct.pack("<II", kind, 8 + len(body)) + body


def _mode(mode: int, window: int, viewport: int) -> list[bytes]:
    return [_record(17, struct.pack("<I", mode)), _record(9, struct.pack("<ii", window, window)),
            _record(11, struct.pack("<ii", viewport, viewport))]  # fmt: skip


_SCALED = (0, 0, 576, 288)
"""The plain destination in logical units of 1440 a device inch (100 device pixels)."""
STEPS: dict[str, tuple[list[bytes], tuple[int, int, int, int], list[bytes]]] = {
    "anisotropic": (_mode(8, 1440, 100), _SCALED, []),
    "viewport scaled": ([*_mode(8, 1440, 50), _record(31, struct.pack("<4i", 2, 1, 2, 1))],
                        _SCALED, []),
    "window scaled": ([*_mode(8, 2880, 100), _record(32, struct.pack("<4i", 1, 2, 1, 2))],
                      _SCALED, []),
    "isotropic": (_mode(7, 1440, 100), _SCALED, []),
    "high metric": ([_record(17, struct.pack("<I", 3))], (0, 0, 1016, -508), []),
    "world scaled": ([_record(35, struct.pack("<6f", 0.5, 0, 0, 0.5, 0, 0))], (0, 0, 80, 40), []),
    "window origin": ([_record(10, struct.pack("<ii", 10, 5))], (10, 5, 40, 20), []),
    "viewport origin": ([_record(12, struct.pack("<ii", -10, -5))], (10, 5, 40, 20), []),
    "saved state": ([_record(33, b"")], (0, 0, 40, 20), [_record(34, struct.pack("<i", -1))]),
    "comment": ([_record(70, struct.pack("<I", 12) + b"GDIC" + struct.pack("<I", 0x80000001))],
                (0, 0, 40, 20), []),
    "viewport scaled in a saved state": (
        [_record(33, b""), *_mode(8, 1440, 50), _record(31, struct.pack("<4i", 2, 1, 2, 1))],
        _SCALED, [_record(34, struct.pack("<i", -1))]),
    "viewport halved": ([*_mode(8, 1440, 200), _record(31, struct.pack("<4i", 1, 2, 1, 2))],
                                   _SCALED, []),
}  # fmt: skip
"""Each mapping step: its records, the plain destination in its units, the records after."""


def emf(m: Metafile) -> bytes:
    """The EMF ``m`` describes: a header, state, one ``EMR_STRETCHDIBITS``, the end."""
    info, bits = _dib(m)
    per = 2540 / 100 / 1  # hundredths of a millimeter a device pixel (0.254 mm)
    frame = tuple(round(v * per) for v in m.frame)
    bounds = m.bounds or m.frame
    inclusive = (bounds[0], bounds[1], bounds[2] - 1, bounds[3] - 1)
    records = []
    scale = 1440 / 100 if m.mapped else 1  # logical units a device pixel

    def logical(rect: tuple[int, int, int, int]) -> tuple[int, ...]:
        return tuple(round(v * scale) for v in rect)

    if m.mapped:
        records += [
            _record(70, struct.pack("<I", 12) + b"GDIC" + struct.pack("<I", 0x80000001)),
            _record(33, b""),  # SAVEDC
            _record(17, struct.pack("<I", 8)),  # MM_ANISOTROPIC
            _record(9, struct.pack("<ii", 1440, 1440)),  # window extent
            _record(10, struct.pack("<ii", 0, 0)),
            _record(11, struct.pack("<ii", 50, 50)),  # viewport extent, scaled by 2 next
            _record(31, struct.pack("<4i", 2, 1, 2, 1)),  # SCALEVIEWPORTEXTEX
            _record(33, b""),
        ]
    after: list[bytes] = []
    if m.step is not None:
        before, dest, after = STEPS[m.step]
        records += before
    if m.clip is not None:
        records.append(_record(30, struct.pack("<4i", *logical(m.clip))))
    if m.region is not None:
        rect = struct.pack("<4i", *m.region)
        data = struct.pack("<IIII", 32, 1, 1, 16) + rect + rect
        records.append(_record(75, struct.pack("<II", len(data), 5) + data))
    x, y, cx, cy = dest if m.step is not None else logical(m.dest)
    sx, sy, scx, scy = m.source or (0, 0, *m.size)
    head = 80
    body = (
        struct.pack("<4i", *inclusive)
        + struct.pack("<6i", x, y, sx, sy, scx, scy)
        + struct.pack("<4I", head, len(info), head + len(info), len(bits))
        + struct.pack("<II", 0, 0x00CC0020)
        + struct.pack("<ii", cx, cy)
        + info
        + bits
    )
    records.append(_record(81, body))
    records += after
    if m.mapped:
        records += [_record(34, struct.pack("<i", -1)), _record(34, struct.pack("<i", -1))]
    records.append(_record(14, struct.pack("<III", 0, 16, 20)))
    size = 108 + sum(len(r) for r in records)
    header = (
        struct.pack("<II", 1, 108)
        + struct.pack("<4i", *inclusive)
        + struct.pack("<4i", *frame)
        + struct.pack("<IIIIHHIII", 0x464D4520, 0x10000, size, len(records) + 1, 1, 0, 0, 0, 0)
        + struct.pack("<2i", *DEVICE)
        + struct.pack("<2i", *MILLIMETERS)
        + struct.pack("<III", 0, 0, 0)
        + struct.pack("<2i", MILLIMETERS[0] * 1000, MILLIMETERS[1] * 1000)
    )
    return header + b"".join(records)


def _pic(m: Metafile) -> Pic:
    return Pic("oneCell", image=emf(m), content_type=EMF)


def _case(group: str, name: str, m: Metafile) -> _Case:
    return _Case(group, name, (_pic(m),), m.colors)


GROUPS: tuple[tuple[str, tuple[_Case, ...]], ...] = (
    ("formats", (
        _Case("formats", "png", (Pic("oneCell", image=png(40, 20)),)),
        _case("formats", "24 bits", Metafile()),
        _case("formats", "8 bits", Metafile(depth=8)),
        _case("formats", "4 bits", Metafile(depth=4)),
        _case("formats", "1 bit", Metafile(depth=1, colors=TWO)),
        _case("formats", "RLE8", Metafile(depth=8, rle=True)),
    )),
    ("place", (
        _case("place", "32 bits", Metafile(depth=32)),
        _case("place", "top-left quarter", Metafile(dest=(0, 0, 20, 10))),
        _case("place", "middle half", Metafile(dest=(10, 5, 20, 10))),
        _case("place", "bounds unlike the frame", Metafile(bounds=(10, 5, 30, 15))),
        _case("place", "past the right edge", Metafile(dest=(0, 0, 60, 20))),
        _case("place", "mirrored", Metafile(dest=(40, 0, -40, 20))),
    )),
    ("clip", (
        _case("clip", "clip rectangle, left half", Metafile(clip=(0, 0, 20, 20))),
        _case("clip", "clip region, top half", Metafile(region=(0, 0, 40, 10))),
        _case("clip", "source, right half", Metafile(source=(20, 0, 20, 20))),
        _case("clip", "80 by 40 shrunk", Metafile(size=(80, 40))),
        _case("clip", "20 by 10 stretched", Metafile(size=(20, 10))),
        _case("clip", "mapped as most files", Metafile(mapped=True)),
    )),
    *(
        (group, tuple(_case(group, name, Metafile(step=name)) for name in names))
        for group, names in (
            ("mapping", tuple(STEPS)[:6]),
            ("mapping more", tuple(STEPS)[6:]),
        )
    ),
)  # fmt: skip
CASES: tuple[_Case, ...] = tuple(case for _, cases in GROUPS for case in cases)


def region(case: _Case) -> tuple[int, int]:
    """The region's top-left cell as (column, row), 1-based: a band of 7 rows a group."""
    band = next(b for b, (_, cases) in enumerate(GROUPS) if case in cases)
    k = GROUPS[band][1].index(case)
    return 2 + 4 * k, 2 + 7 * band


def cells(case: _Case) -> tuple[str, str]:
    from openpyxl.utils import get_column_letter

    column, row = region(case)
    return f"{get_column_letter(column)}{row}", f"{get_column_letter(column + 3)}{row + 6}"


def placed(case: _Case) -> list[Pic]:
    column, row = region(case)
    y = (row + 1) * ROW_PT
    return [_at(pic, column * COLUMN_PT, y, case, column * MIDDLE_PT) for pic in case.pics]


def measured() -> list[str]:
    return ["A1", *dict.fromkeys(cell for case in CASES for cell in cells(case))]


def fill(ws: Any) -> list[str]:
    """Nothing to set: default columns and rows; the regions' corners are measured."""
    return measured()


def postprocess(path: Path) -> None:
    add_pictures(path, [pic for case in CASES for pic in placed(case)])


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Pictures"
    found = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return found


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(fill, cells=measured(), out=BUILD_DIR, markers=MARKERS, zooms=ZOOMS,
            name="picture_metafile", postprocess=postprocess)  # fmt: skip
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    return measure_regions(cap, [(c.group, c.name, cells(c), c.colors) for c in CASES])


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``picture_metafile.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: picture_metafile\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        found = build(args.folder / "picture_metafile.xlsx")
        print(f"{len(found)} cells in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
