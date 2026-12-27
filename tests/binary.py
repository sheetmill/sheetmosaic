"""Binary workbooks for the tests: the records of an ``.xlsb`` part, read, written and replaced.

No library writes the format, so a test starts from a file Excel saved (``tests/files``) and edits
its records ([MS-XLSB] 2.1.4: a type in one or two bytes, a size in one to four, the data).
"""

from __future__ import annotations

import io
import struct
import tarfile
import zipfile
from collections.abc import Iterable, Iterator
from pathlib import Path

ARCHIVE = Path(__file__).resolve().parent / "files" / "binary_twins.tar.xz"
"""Workbooks Excel for Mac saved in both formats, ``name.xlsx`` beside ``name.xlsb``.

They are xlio's, which describes how each was made: see ``binary_twins`` and ``binary_pivots`` in
https://github.com/sheetmill/xlio/blob/v0.13.0/CAPTURING.md."""
WINDOWS_ARCHIVE = ARCHIVE.with_name("windows_twins.tar.xz")
"""The same workbooks as Excel for Windows saved them (``windows_twins`` on that page)."""

NAME = 39
"""A defined name (``BrtName``)."""
BEGIN_CELLS, END_CELLS, END_SHEET = 145, 146, 130


def twins(folder: Path, source: Path = ARCHIVE) -> list[tuple[Path, Path]]:
    """The archive's workbooks in ``folder``: each ``.xlsx`` with its ``.xlsb``."""
    with tarfile.open(source) as archive:
        archive.extractall(folder, filter="data")
    return [(p, p.with_suffix(".xlsb")) for p in sorted(folder.glob("*.xlsx"))]


def records(data: bytes) -> Iterator[tuple[int, bytes]]:
    at = 0
    while at < len(data):
        kind = data[at]
        at += 1
        if kind & 0x80:
            kind = kind & 0x7F | (data[at] & 0x7F) << 7
            at += 1
        size = shift = 0
        while True:
            byte = data[at]
            at += 1
            size |= (byte & 0x7F) << shift
            shift += 7
            if not byte & 0x80:
                break
        yield kind, data[at : at + size]
        at += size


def record(kind: int, data: bytes = b"") -> bytes:
    head = bytes([kind]) if kind < 0x80 else bytes([kind & 0x7F | 0x80, kind >> 7])
    size = len(data)
    while size > 0x7F:
        head += bytes([size & 0x7F | 0x80])
        size >>= 7
    return head + bytes([size]) + data


def wide(text: str) -> bytes:
    """A string behind its 32-bit count."""
    return struct.pack("<I", len(text)) + text.encode("utf-16-le")


def row(number: int) -> bytes:
    """A row's record (``BrtRowHdr``), from 0: the default height and no spans."""
    return record(0, struct.pack("<IIHBBBI", number, 0, 300, 0, 0, 0, 0))


def formula_cell(column: int, tokens: bytes, value: float = 0.0) -> bytes:
    """A number a formula gives (``BrtFmlaNum``)."""
    head = struct.pack("<IIdHI", column, 0, value, 0, len(tokens))
    return record(9, head + tokens + struct.pack("<I", 0))


def with_part(source: Path, target: Path, part: str, chunks: Iterable[bytes]) -> Path:
    """``source`` copied to ``target`` with ``part`` made of ``chunks``, written as they come."""
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            if info.filename != part:
                new.writestr(info, old.read(info.filename))
        with new.open(part, "w") as out:
            for chunk in chunks:
                out.write(chunk)
    return target


def before(data: bytes, last: int, added: bytes) -> bytes:
    """A part's records with ``added`` before its first record of type ``last``."""
    out = io.BytesIO()
    placed = False
    for kind, body in records(data):
        if kind == last and not placed:
            out.write(added)
            placed = True
        out.write(record(kind, body))
    assert placed, last
    return out.getvalue()
