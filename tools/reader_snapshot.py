"""Snapshot what sheetmosaic's reader gives for a folder of workbooks, and diff two snapshots.

Used to change the reader without changing what it reads: snapshot a corpus with the version
before the change and with the one after, and every difference is listed for a reason to be
given. One JSON line per workbook and per sheet: the sheet list, the default sheet and the
workbook's notices, and for each sheet digests of its values, styles, runs, columns, rows,
merges, links and outline, the rows the file lists, its sheet format, view, print layout, its
notices with their cells, and its filters when it has any. A value is digested as what it is,
not as it prints: an error by its text and ``ERROR.TYPE``, the other values (``bool``, numbers,
dates as serial numbers, text) by Python's ``repr``; every other digested item is built of those
and of sheetmosaic's own dataclasses (``tests/test_reader_snapshot.py`` checks it).

Volatile functions are held still: xlrecalc's clock reads ``FIXED_NOW`` and ``random`` is
reseeded for each workbook, so two snapshots of one tree agree. Each sheet's record counts the
formula cells that call a volatile function (``volatile``), and ``diff`` reports how many were
held and how many differing values sit on sheets that have them.

    find CORPUS -name '*.xlsx' > list.txt
    python tools/reader_snapshot.py sweep OLD/src list.txt a.jsonl
    python tools/reader_snapshot.py sweep src list.txt b.jsonl --workers 6
    python tools/reader_snapshot.py diff a.jsonl b.jsonl

``sweep SRC LIST OUT [--workers N] [--chunk C] [--limit GIB] [--seconds S] [--order TIMES]
[--budget B]`` cuts LIST into chunks of C files (default 100) and runs ``snap`` on N of them at
a time (default 4), each in a child process with ``PYTHONPATH=SRC``, so each version is read
from its own source tree, and each under ``tests/watchdog.py``, which kills a chunk past GIB GiB
(default 4) or S seconds (no limit by default); a new chunk starts as one ends, and the output
holds each workbook's records at its place in LIST. ``OUT``'s ``.times.tsv`` (``a.jsonl`` gives
``a.times.tsv``) holds each workbook's seconds and path: given to the next sweep as TIMES, it
takes the workbooks longest first, one past B seconds (default 20) in a chunk of its own and the
others packed up to B seconds, so that a slow workbook holds no others behind it; the output is
the same file in any order. ``OUT``'s ``.peaks.tsv`` holds each chunk's peak resident size in
MiB, as the watchdog read it, its seconds, its number of workbooks, its first workbook and how it
ended (``ok``, or why it was stopped), in the order the chunks ran, and the largest is printed:
with C = 1 that is each workbook's peak. Set N so that N times a worker's peak (its largest
workbook's) stays well under the machine's memory. Each read is bounded by ``max_cells`` (2,000,000)
besides. ``snap LIST OUT [START STOP]`` snapshots lines START to STOP of LIST; ``diff A B
[EXAMPLES] [--known FILE]`` prints how many records differ in each field, with a few examples of
each, then every record of B that raises, by error type (``raises``), and exits 1 if a crash, an
error other than a documented refusal, is not listed in FILE. Each worksheet is also laid out and
rendered as a user calls it (the ``excel`` layout to HTML, ``characters`` to text): ``layout`` and
``pages`` digest the results, ``layout_error`` names the stage that raised. In ``pages`` a count of
characters decides which numbers the text shows, as in every release up to 0.13.0 (the package
keeps that decision for ``scale``), so that it compares with their snapshots. What the text view
shows now is in fields of its own: ``html`` and ``text``, digests of the two outputs, and
``text_view``, the text view beside the ``excel`` layout: the numbers, dates, logical and error
values laid out, those whose text differs from the ``excel`` layout's (none should; ``diff`` prints
their sum and names the sheets), the columns wider than their width in Excel, and by how many
characters together.

A snapshot depends on this tool's records as well as on the reader, so two snapshots compare
only when taken with the same version of the tool.

``sample LIST OUT SNAPSHOT... [--with FIELD ...] [--random N]`` writes a smaller list, a quick
tier, in LIST's order: every file whose records differ between any two consecutive SNAPSHOTs
given (oldest first), every file with a sheet whose FIELD (``runs``, ``outline``, ``links``,
...) is not that field's most common value in the first snapshot (the files carrying a
feature), and N more files drawn from the rest of LIST (default 300, with a fixed seed, so the
tier is the same each time):

    python tools/reader_snapshot.py sample list.txt quick.txt a.jsonl b.jsonl ... [--with FIELD]
    python tools/reader_snapshot.py sweep src quick.txt q.jsonl
"""

from __future__ import annotations

import collections
import contextlib
import hashlib
import itertools
import json
import os
import random
import re
import sys
import time
import warnings
from collections.abc import Iterable, Iterator
from pathlib import Path
from typing import Any

MAX_CELLS = 2_000_000


def _digest(items: Iterable[Any]) -> str:
    found = hashlib.sha1(usedforsecurity=False)
    for item in items:
        found.update(repr(item).encode("utf-8", "backslashreplace"))
        found.update(b"\0")
    return found.hexdigest()[:12]


def _value(value: Any) -> Any:
    """What a cell value is, for its digest.

    An error is its text and ``ERROR.TYPE``, so that a change in how errors print moves no
    digest; any other value is its ``repr``, which Python defines for ``bool``, ``int``,
    ``float`` (dates are serial numbers) and ``str``.
    """
    if type(value).__name__ == "ExcelError":
        return ("error", str(value), getattr(value, "error_type", None))
    return repr(value)


REFUSALS = ("PackageError", "LimitError", "NotAWorksheetError")
"""sheetmosaic's documented refusals: a record that raises one is a result, not a crash."""


def _rendered(sheet: Any) -> dict[str, Any]:
    """What a user's call makes of the sheet, as digests.

    The ``excel`` layout and its HTML page, and the ``characters`` layout and its text; the stage
    that raised and its error, if one did (``layout_error``).
    """
    import sheetmosaic

    stage = "layout excel"
    try:
        excel = sheet.layout("excel")
        found = {
            "layout": _digest(
                [
                    *((c.index, c.width_pt, c.added) for c in excel.columns),
                    *((r.index, r.height_pt, r.added) for r in excel.rows),
                    *((d.left, d.top, d.width, d.height) for d in excel.pictures),
                    *sorted(f"{n.code}:{n.count}" for n in excel.notices),
                ]
            )
        }
        stage = "render html"
        html = sheetmosaic.render(excel, "html", on_notice="ignore")
        stage = "layout characters"
        with _counting() as differs:
            characters = sheet.layout("characters")
            stage = "render text"
            text = sheetmosaic.render(characters, "text", on_notice="ignore")
        found["pages"] = _digest([html, text])
        if differs:
            widths = {c.index: c.width for c in characters.columns}
            stage = "layout characters"
            characters = sheet.layout("characters")
            found["text_view"] = _text_view(excel, characters, widths)
            stage = "render text"
            text = sheetmosaic.render(characters, "text", on_notice="ignore")
            found |= {"html": _digest([html]), "text": _digest([text])}
    except Exception as error:  # a crash is a result to count (diff)
        return {"layout_error": f"{stage}: {type(error).__name__}: {str(error)[:120]}"}
    return found


@contextlib.contextmanager
def _counting() -> Iterator[bool]:
    """Let a count of characters decide the numbers of ``characters`` layouts.

    Gives whether that differs from what the sheetmosaic read does by itself: a release up to
    0.13.0 knows nothing else.
    """
    from sheetmosaic import _layout

    own = getattr(_layout, "_as_excel", None)
    if own is None:
        yield False
        return
    _layout._as_excel = lambda draft: False
    try:
        yield True
    finally:
        _layout._as_excel = own


def _text_view(excel: Any, characters: Any, widths: dict[int, int]) -> list[int]:
    """Values, those unlike the ``excel`` layout's, columns widened and characters added.

    ``widths`` are the columns' by index as a count of characters gives them.
    """
    texts = {}
    for row in excel.rows:
        for cell in row.cells:
            if cell.cell.kind not in ("empty", "text"):
                texts[cell.row, cell.column] = cell
    values = unlike = 0
    for row in characters.rows:
        for cell in row.cells:
            other = texts.get((cell.row, cell.column))
            if other is None:
                continue
            values += 1
            unlike += not _same_text(cell, other)
    grown = [c.width - widths[c.index] for c in characters.columns if c.index in widths]
    return [values, unlike, sum(1 for g in grown if g), sum(grown)]


def _same_text(cell: Any, other: Any) -> bool:
    """Whether two layouts show one value alike.

    Alike are two runs of ``#`` of any length, and two texts whose ``*`` fills alone differ, each
    as long as its layout's column.
    """
    if cell.overflow or other.overflow:
        return bool(cell.overflow and other.overflow)
    a, b = cell.text, other.text
    for char in re.findall(r"\*(.)", cell.cell.number_format or "", re.DOTALL):
        a, b = a.replace(char, ""), b.replace(char, "")
    return bool(a == b)


def _sheet(book: Any, name: str) -> dict[str, Any]:
    sheet = book.sheet(name)
    return _read(sheet) | _rendered(sheet)


def _read(sheet: Any) -> dict[str, Any]:
    cells = [cell for row in sheet.cells for cell in row]
    return {
        "ref": str(sheet.ref),
        "used": str(sheet.used_range),
        "values": _digest((c.row, c.column, c.kind, _value(c.value)) for c in cells),
        "styles": _digest(c.style for c in cells),
        "runs": _digest((c.row, c.column, c.runs) for c in cells if c.runs),
        "cols": _digest((c.index, c.width, c.hidden) for c in sheet.columns),
        "rows": _digest((r.index, r.height, r.hidden) for r in sheet.rows),
        "listed": _digest(r.index for r in sheet.rows if r.listed),
        "format": repr(
            (
                sheet.state,
                sheet.date1904,
                sheet.default_column_width,
                sheet.base_column_width,
                sheet.default_row_height,
                sheet.has_sheet_format,
                sheet.custom_row_height,
                sheet.zero_row_height,
                sheet.thick_top,
                sheet.thick_bottom,
                sheet.show_headings,
            )
        ),
        "merges": _digest(map(str, sheet.merges)),
        "view": repr(sheet.view),
        "print": repr(
            (sheet.print_areas, sheet.print_area_problem, sheet.row_breaks, sheet.column_breaks)
        ),
        "links": _digest((c.row, c.column, c.hyperlink) for c in cells if c.hyperlink),
        "notices": sorted(f"{n.code}:{n.count}" for n in sheet.notices),
        "notice_cells": _digest(
            sorted((n.code, tuple(map(str, n.cells))) for n in sheet.notices if n.cells)
        ),
        "normal": repr(sheet.normal_font),
        "grid": repr((sheet.show_gridlines, sheet.grid_color)),
        "outline": _digest(
            [
                *(
                    (r.index, r.outline_level, r.collapsed)
                    for r in sheet.rows
                    if r.outline_level or r.collapsed
                ),
                *(
                    (c.index, c.outline_level, c.collapsed)
                    for c in sheet.columns
                    if c.outline_level or c.collapsed
                ),
                repr(sheet.outline),
            ]
        ),
    } | _filters(sheet)


def _filters(sheet: Any) -> dict[str, str]:
    """The sheet's filters, when it has any (a reader without them records nothing)."""
    found = getattr(sheet, "autofilters", ())
    return {"autofilters": repr(found)} if found else {}


def _default(book: Any) -> str | None:
    """The sheet ``book.sheet()`` reads, without reading it: a private name, held by both sides."""
    try:
        return str(book._default_sheet_name())
    except Exception as error:  # a workbook without one is a result to compare
        return f"{type(error).__name__}: {str(error)[:120]}"


FIXED_NOW = (2026, 1, 1, 12, 0, 0)
"""The instant every snapshot computes NOW() and TODAY() at, so two runs agree."""


def _hold_still() -> None:
    """Pin xlrecalc's clock (its private date modules, checked here to import ``datetime as dt``).

    Volatile functions (NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY) and every cell resting on
    them would otherwise differ between two sweeps of one tree; random is reseeded per file.
    """
    import datetime as dt
    import types

    class _Fixed(dt.datetime):
        @classmethod
        def now(cls, tz: Any = None) -> Any:
            return cls(*FIXED_NOW, tzinfo=tz)  # the class the engine checks a clock against

    class _Day(dt.date):
        @classmethod
        def today(cls) -> Any:
            return dt.date(*FIXED_NOW[:3])

    shim = types.ModuleType("dt_fixed")
    shim.__dict__.update(dt.__dict__)
    shim.__dict__.update(datetime=_Fixed, date=_Day)
    from xlrecalc import _engine, _numtext
    from xlrecalc._functions import _datetime

    modules = [_engine, _numtext, _datetime]
    try:  # conditional formats' formulas read the clock here (the layout), from xlrecalc 0.16
        from xlrecalc import _conditional

        modules.append(_conditional)
    except ImportError:
        pass
    for module in modules:
        if getattr(module, "dt", None) is not dt:
            raise RuntimeError(f"{module.__name__} no longer imports datetime as dt")
        module.dt = shim  # type: ignore[attr-defined]
    # sheetmosaic's one clock, which it gives xlrecalc's Loader (now=): the same moment, as the
    # class xlrecalc now checks it against. A release without that clock has nothing to pin.
    from sheetmosaic import _cf_period

    if hasattr(_cf_period, "now"):
        _cf_period.now = lambda: _Fixed(*FIXED_NOW)  # type: ignore[attr-defined]


def _volatile(path: str) -> dict[str, int]:
    """Each worksheet's formula cells that call a volatile function in their own text."""
    import xlio
    from xlrecalc._opening import Volatility

    found: dict[str, int] = {}
    test = Volatility(())
    with xlio.open(path) as book:
        for sheet in book.sheets:
            if sheet.kind != "worksheet":
                continue
            found[sheet.name] = sum(
                1 for c in sheet.cells() if c.formula is not None and test.own(c.formula.text or "")
            )
    return found


def snap(
    listing: str, out: str, start: int = 0, stop: int | None = None, index: str | None = None
) -> None:
    """Append the records of lines ``start`` to ``stop`` of ``listing`` to ``out``.

    With ``index``, each workbook's count of records and its seconds go to that file, one line
    each once its records are written (``sweep`` places the records and keeps the times).
    """
    import time

    import sheetmosaic

    _hold_still()

    limits = sheetmosaic.ReadLimits(max_cells=MAX_CELLS)
    paths = [p for p in Path(listing).read_text().split("\n") if p][start:stop]
    counted = open(index, "a", encoding="utf-8") if index else None  # noqa: SIM115
    with open(out, "a", encoding="utf-8") as handle:
        for path in paths:
            started, written = time.perf_counter(), handle.tell()
            warnings.simplefilter("ignore")
            random.seed(0)
            try:
                volatile = _volatile(path)
            except Exception:
                volatile = {}
            try:
                with sheetmosaic.open(path, limits=limits, platform="mac") as book:
                    infos = [(i.name, i.kind, i.state, i.tab_color) for i in book.sheets]
                    head = {
                        "file": path,
                        "sheets": infos,
                        "default": _default(book),
                        "notices": sorted(f"{n.code}:{n.count}" for n in book.notices),
                    }
                    handle.write(json.dumps(head) + "\n")
                    for name, *_ in infos:
                        try:
                            record = _sheet(book, name)
                        except Exception as error:  # every refusal is a result to compare
                            record = {"error": f"{type(error).__name__}: {str(error)[:120]}"}
                        record["volatile"] = volatile.get(name, 0)
                        handle.write(json.dumps({"file": path, "sheet": name, **record}) + "\n")
            except Exception as error:
                failure = f"{type(error).__name__}: {str(error)[:120]}"
                handle.write(json.dumps({"file": path, "error": failure}) + "\n")
            handle.flush()
            if counted:
                lines = _count_lines(out, written)
                counted.write(f"{lines}\t{time.perf_counter() - started:.3f}\n")
                counted.flush()
    if counted:
        counted.close()


def _count_lines(path: str, offset: int) -> int:
    with open(path, "rb") as handle:
        handle.seek(offset)
        return handle.read().count(b"\n")


def sweep(
    source: str,
    listing: str,
    out: str,
    workers: int = 4,
    chunk: int = 100,
    limit_gib: float = 4.0,
    seconds: float = float("inf"),
    order: str | None = None,
    budget: float = 20.0,
) -> None:
    """Snapshot ``listing`` with the sheetmosaic under ``source``, ``workers`` chunks at a time.

    The list is cut into chunks, each snapshotted by ``snap`` in a child process under
    ``tests/watchdog.py`` (killed past ``limit_gib`` GiB, or past ``seconds``), and the next
    chunk starts as one ends. Without ``order``, a chunk is ``chunk`` files in the list's order.
    With ``order`` (a times file, below), the workbooks it times are taken longest first: one
    past ``budget`` seconds is a chunk of its own, the others are packed up to ``budget`` seconds
    and ``chunk`` files, and the chunks start longest first, so that a slow workbook holds no
    others behind it; the workbooks it does not time follow, ``chunk`` at a time in the list's
    order. Either way the output holds each workbook's records at its place in the list, the
    same file whatever the order, and ``OUT``'s ``.times.tsv`` beside it holds each workbook's
    seconds and path in the list's order: the next sweep's ``order``.
    """
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from concurrent.futures import ThreadPoolExecutor

    from tests.watchdog import GIB, run

    paths = [line for line in Path(listing).read_text().split("\n") if line]
    count = len(paths)
    if order is None:
        chunks = [list(range(s, min(s + chunk, count))) for s in range(0, count, chunk)]
    else:
        chunks = _packed(paths, _times(order), chunk, budget)
    parts = [f"{out}.{k}" for k in range(len(chunks))]
    for part in parts:
        for suffix in ("", ".list", ".index"):
            Path(part + suffix).unlink(missing_ok=True)
    os.environ["PYTHONPATH"] = os.path.abspath(source)  # the children read this sheetmosaic

    peaks: list[str] = []

    def one(k: int) -> str | None:
        Path(parts[k] + ".list").write_text("".join(paths[i] + "\n" for i in chunks[k]))
        command = [sys.executable, os.path.abspath(__file__), "snap",
                   os.path.abspath(parts[k] + ".list"), os.path.abspath(parts[k]),
                   "--index", os.path.abspath(parts[k] + ".index")]  # fmt: skip
        start = time.monotonic()
        result = run(command, limit=int(limit_gib * GIB), seconds=seconds, capture=True)
        ended = result.killed or (f"rc={result.returncode}" if result.returncode else "ok")
        peaks.append(  # one append a chunk: whole lines, whatever the threads' order
            f"{result.peak >> 20}\t{time.monotonic() - start:.1f}\t{len(chunks[k])}\t"
            f"{paths[chunks[k][0]]}\t{ended}\n"
        )
        if result.killed or result.returncode:
            why, at = result.killed or result.returncode, chunks[k]
            if at == list(range(at[0], at[-1] + 1)):
                return f"files {at[0]} to {at[-1] + 1}: {why}"
            return f"files {', '.join(map(str, at))} of the list: {why}"
        return None

    with ThreadPoolExecutor(workers) as pool:
        failures = [f for f in pool.map(one, range(len(chunks))) if f]
    placed: list[list[str]] = [[] for _ in paths]
    spent: list[str | None] = [None] * count
    for k, part in enumerate(parts):
        lines = (
            Path(part).read_text(encoding="utf-8").splitlines(True) if Path(part).exists() else []
        )
        index = Path(part + ".index")
        rows = index.read_text().split("\n")[:-1] if index.exists() else []
        at = 0
        for i, row in zip(chunks[k], rows, strict=False):
            took, used = row.split("\t")
            placed[i] = lines[at : at + int(took)]
            spent[i] = used
            at += int(took)
        if at < len(lines):  # a workbook the chunk did not finish: its records so far
            placed[chunks[k][len(rows)]] = lines[at:]
        for suffix in ("", ".list", ".index"):
            Path(part + suffix).unlink(missing_ok=True)
    with open(out, "w", encoding="utf-8") as joined:
        for lines in placed:
            joined.writelines(lines)
    Path(out).with_suffix(".peaks.tsv").write_text("".join(peaks))
    if peaks:
        top = max(peaks, key=lambda line: int(line.split("\t", 1)[0])).split("\t")
        print(f"largest chunk peak {top[0]} MiB ({top[2]} workbooks from {top[3]})")
    times = Path(out).with_suffix(".times.tsv")
    times.write_text("".join(f"{t}\t{p}\n" for t, p in zip(spent, paths, strict=True) if t))
    if failures:
        raise SystemExit("chunks failed: " + "; ".join(failures))


def _times(path: str) -> dict[str, float]:
    """A times file: one ``seconds<TAB>path`` line a workbook, as ``sweep`` writes it."""
    found: dict[str, float] = {}
    for line in Path(path).read_text(encoding="utf-8").split("\n"):
        if line:
            seconds, name = line.split("\t", 1)
            found[name] = max(found.get(name, 0.0), float(seconds))
    return found


def _packed(
    paths: list[str], times: dict[str, float], chunk: int, budget: float
) -> list[list[int]]:
    """The chunks, longest first, as ``sweep`` describes them: positions in ``paths``."""
    timed = sorted((i for i, p in enumerate(paths) if p in times), key=lambda i: -times[paths[i]])
    chunks: list[list[int]] = []
    current: list[int] = []
    load = 0.0
    for i in timed:
        cost = times[paths[i]]
        if current and (load + cost > budget or len(current) == chunk):
            chunks.append(current)
            current, load = [], 0.0
        current.append(i)
        load += cost
    if current:
        chunks.append(current)
    rest = [i for i, p in enumerate(paths) if p not in times]
    chunks += [rest[s : s + chunk] for s in range(0, len(rest), chunk)]
    return chunks


def _load(path: str) -> dict[tuple[str, str | None, bool], dict[str, Any]]:
    found = {}
    for line in Path(path).read_text(encoding="utf-8").splitlines():
        record = json.loads(line)
        found[(record["file"], record.get("sheet"), "sheets" in record)] = record
    return found


def raises(after: str, known: str | None = None) -> int:
    """Print the records of ``after`` that raise, by error type; the number of crashes.

    A refusal (``REFUSALS``) is a result. Any other error is a crash unless ``known`` lists it:
    a line ``FILE<TAB>SHEET<TAB>ERROR`` (the file's name, the sheet as recorded, the error's text up
    to its first colon), ``#`` for a comment.
    """
    listed = set()
    if known:
        for line in Path(known).read_text(encoding="utf-8").splitlines():
            if line.strip() and not line.startswith("#"):
                name, sheet, kind = [*line.split("\t"), "", ""][:3]
                listed.add((name, sheet, kind))
    kinds: collections.Counter[str] = collections.Counter()
    crashes: list[tuple[str, str, str]] = []
    for line in Path(after).read_text(encoding="utf-8").splitlines():
        record = json.loads(line)
        for field in ("error", "layout_error"):
            if field not in record:
                continue
            text = record[field]
            kind = text.split(": ")[1] if field == "layout_error" else text.split(":")[0]
            kinds[f"{field} {kind}"] += 1
            if kind in REFUSALS:
                continue
            name, sheet = record["file"].rsplit("/", 1)[-1], record.get("sheet") or ""
            if (name, sheet, kind) not in listed:
                crashes.append((name, sheet, text))
    print("raised: " + (", ".join(f"{k} {n}" for k, n in kinds.most_common()) or "none"))
    print(f"crashes not listed as known: {len(crashes)}")
    for name, sheet, text in crashes[:20]:
        print(f"  {name} [{sheet}] {text}")
    return len(crashes)


def diff(before: str, after: str, examples: int = 3) -> None:
    """Print how many records differ in each field, with ``examples`` of each.

    Only fields both records hold are compared: a field one snapshot lacks (an older tool's) is
    named once, with how many records hold it.
    """
    a, b = _load(before), _load(after)
    only_a, only_b = a.keys() - b.keys(), b.keys() - a.keys()
    print(f"records: {len(a)} and {len(b)}; only before {len(only_a)}, only after {len(only_b)}")
    fields: collections.Counter[str] = collections.Counter()
    shown: dict[str, list[tuple[str, str | None, Any, Any]]] = collections.defaultdict(list)
    one_side: collections.Counter[str] = collections.Counter()
    for key in sorted(a.keys() & b.keys(), key=str):
        for field in sorted(set(a[key]) ^ set(b[key])):
            if field not in ("error", "layout_error"):
                one_side[field] += 1
        for field in sorted(set(a[key]) & set(b[key])):
            if a[key].get(field) != b[key].get(field):
                fields[field] += 1
                if len(shown[field]) < examples:
                    name = key[0].rsplit("/", 1)[-1]
                    shown[field].append((name, key[1], a[key].get(field), b[key].get(field)))
    held = [r.get("volatile", 0) for r in b.values()]
    print(
        f"volatile formula cells held still (NOW, TODAY at {FIXED_NOW}, random seeded): "
        f"{sum(held)} in {sum(1 for h in held if h)} sheets"
    )
    on_volatile = sum(
        1
        for key in a.keys() & b.keys()
        if a[key].get("values") != b[key].get("values") and b[key].get("volatile")
    )
    print(f"of the values that differ, on sheets with volatile formulas: {on_volatile}")
    if one_side:
        print(
            "fields only one side holds (not compared): "
            + ", ".join(f"{f} in {n}" for f, n in one_side.most_common())
        )
    _print_text_view(b)
    for field, n in fields.most_common():
        print(f"\n{field}: {n}")
        for name, sheet, x, y in shown[field]:
            print(f"  {name} [{sheet}]\n    before {str(x)[:160]}\n    after  {str(y)[:160]}")
    for key in sorted(only_a, key=str)[:examples] + sorted(only_b, key=str)[:examples]:
        print("only one side:", key[0].rsplit("/", 1)[-1], key[1])


def _print_text_view(after: dict[tuple[str, str | None, bool], dict[str, Any]]) -> None:
    """The text view beside the ``excel`` layout, over a snapshot that recorded it."""
    records = [(key, r["text_view"]) for key, r in after.items() if "text_view" in r]
    if not records:
        return
    values, unlike, widened, added = (sum(t[k] for _, t in records) for k in range(4))
    print(
        f"text view: {values} values in {len(records)} sheets, {unlike} unlike the excel layout's; "
        f"{widened} columns widened by {added} characters"
    )
    for key, found in records:
        if found[1]:
            print(f"  unlike: {key[0].rsplit('/', 1)[-1]} [{key[1]}] {found[1]} of {found[0]}")


def sample(
    listing: str, out: str, snapshots: list[str], fields: list[str], extra: int = 300
) -> None:
    """Write the quick tier's list: see the module's docstring."""
    paths = [p for p in Path(listing).read_text().split("\n") if p]
    loaded = [_load(path) for path in snapshots]
    chosen: set[str] = set()
    for a, b in itertools.pairwise(loaded):
        for key in a.keys() | b.keys():
            before, after = a.get(key, {}), b.get(key, {})
            shared = before.keys() & after.keys() if before and after else {"file"}
            # Fields one snapshot lacks (an older format) are not differences.
            if not (before and after) or any(before[f] != after[f] for f in shared):
                chosen.add(key[0])
    for field in fields:
        values = collections.Counter(r.get(field) for r in loaded[0].values() if "sheet" in r)
        common = values.most_common(1)[0][0] if values else None
        chosen.update(
            key[0] for key, r in loaded[0].items() if "sheet" in r and r.get(field) != common
        )
    rest = [p for p in paths if p not in chosen]
    chosen.update(random.Random(0).sample(rest, min(extra, len(rest))))
    kept = [p for p in paths if p in chosen]
    Path(out).write_text("".join(f"{p}\n" for p in kept), encoding="utf-8")
    print(f"{len(kept)} of {len(paths)} files")


def main(argv: list[str]) -> None:
    """The command line: ``snap``, ``sweep``, ``diff`` or ``sample``."""
    if len(argv) >= 3 and argv[0] == "snap":
        rest, index = argv[3:], None
        if "--index" in rest:
            at = rest.index("--index")
            index = rest[at + 1]
            rest = rest[:at] + rest[at + 2 :]
        bounds = [int(v) for v in rest[:2]]
        start = bounds[0] if bounds else 0
        stop = bounds[1] if len(bounds) > 1 else None
        snap(argv[1], argv[2], start, stop, index=index)
    elif len(argv) >= 4 and argv[0] == "sweep":
        options = dict(zip(argv[4::2], argv[5::2], strict=False))
        sweep(
            argv[1],
            argv[2],
            argv[3],
            workers=int(options.get("--workers", 4)),
            chunk=int(options.get("--chunk", 100)),
            limit_gib=float(options.get("--limit", 4.0)),
            seconds=float(options.get("--seconds", "inf")),
            order=options.get("--order"),
            budget=float(options.get("--budget", 20.0)),
        )
    elif len(argv) >= 3 and argv[0] == "diff":
        rest = argv[3:]
        known = None
        if "--known" in rest:
            at = rest.index("--known")
            known = rest[at + 1]
            rest = rest[:at] + rest[at + 2 :]
        diff(argv[1], argv[2], int(rest[0]) if rest else 3)
        if raises(argv[2], known):
            raise SystemExit(1)
    elif len(argv) >= 4 and argv[0] == "sample":
        snapshots, fields, extra, rest = [], [], 300, argv[3:]
        while rest:
            if rest[0] == "--with":
                fields.append(rest[1])
                rest = rest[2:]
            elif rest[0] == "--random":
                extra = int(rest[1])
                rest = rest[2:]
            else:
                snapshots.append(rest.pop(0))
        sample(argv[1], argv[2], snapshots, fields, extra)
    else:
        raise SystemExit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
