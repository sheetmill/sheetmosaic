"""Backends turn a :class:`~sheetmosaic.RenderedSheet` into text, and :func:`render` drives them.

A backend is any object with a ``name``, the width ``mode`` it needs, and a
``render(sheet, out)`` method that writes to a text stream. It may also declare ``support``, a
mapping from feature code to :class:`~sheetmosaic.Support`; a backend without one has every
feature it is given reported as not shown. The built-in ones are registered by
name; any other object of that shape can be passed to :func:`render` directly, and
:func:`register_backend` gives it a name.
"""

from __future__ import annotations

import io
import os
from collections.abc import Callable
from typing import IO, Any, Literal, Protocol, TextIO, runtime_checkable

import xlformat

from sheetmosaic._model import CellRange, Sheet
from sheetmosaic._notices import Notice, Reason, deliver, merge
from sheetmosaic._package import ReadLimits
from sheetmosaic._picture_model import PictureConverter
from sheetmosaic._rendered import Mode, RenderedSheet
from sheetmosaic.backends.delimited import DelimitedBackend
from sheetmosaic.backends.html import HTMLBackend
from sheetmosaic.backends.markdown import MarkdownBackend
from sheetmosaic.backends.rich import RichBackend
from sheetmosaic.backends.text import TextBackend


@runtime_checkable
class Backend(Protocol):
    """What :func:`render` needs from a backend."""

    name: str
    mode: Mode

    def render(self, sheet: RenderedSheet, out: TextIO, /) -> None:
        """Write the sheet to ``out``."""


_REGISTRY: dict[str, Callable[[], Backend]] = {
    "text": TextBackend,
    "csv": lambda: DelimitedBackend(","),
    "tsv": lambda: DelimitedBackend("\t"),
    "markdown": MarkdownBackend,
    "rich": RichBackend,
    "html": HTMLBackend,
}


def register_backend(name: str, factory: Callable[[], Backend]) -> None:
    """Make a backend available to :func:`render` by name.

    Args:
        name: The name passed as ``to``. An existing name is replaced.
        factory: Called with no arguments for each render, returning the backend.
    """
    _REGISTRY[name] = factory


def backend_names() -> list[str]:
    """The names :func:`render` accepts, sorted."""
    return sorted(_REGISTRY)


def get_backend(to: str | Backend) -> Backend:
    """The backend for a name, or ``to`` itself when it is already a backend.

    Raises:
        ValueError: no backend has that name.
    """
    if isinstance(to, str):
        try:
            return _REGISTRY[to]()
        except KeyError:
            raise ValueError(
                f"no backend named {to!r}; the backends are {backend_names()}"
            ) from None
    return to


def render(
    source: str | os.PathLike[str] | IO[bytes] | Sheet | RenderedSheet,
    to: str | Backend = "text",
    *,
    sheet: str | None = None,
    ref: str | CellRange | None = None,
    out: TextIO | None = None,
    limits: ReadLimits | None = None,
    on_notice: Callable[[Notice], object] | Literal["ignore"] | None = None,
    print_area: bool = False,
    platform: str | xlformat.Platform | None = None,
    regional_settings: xlformat.RegionalSettings | None = None,
    picture_converter: PictureConverter | None = None,
) -> str | None:
    """Render a sheet with a backend.

    Nothing the sheet uses is dropped silently: what the output leaves out or approximates is
    reported (:func:`notices`). By default one :class:`~sheetmosaic.NotShownWarning` summarizes
    it; ``on_notice`` takes each :class:`~sheetmosaic.Notice` instead, or ``"ignore"`` turns the
    warning off for this call.

    Args:
        source: A workbook (path or binary file object), a :class:`~sheetmosaic.Sheet`, or a
            :class:`~sheetmosaic.RenderedSheet`. A rendered sheet laid out in another mode than the
            backend needs is laid out again with default options but its ``notes``, which it
            keeps: lay a sheet out with ``Sheet.layout(notes=...)`` to show its notes.
        to: A backend name (``text``, ``html``, ``csv``, ``tsv``, ``markdown``, ``rich``) or a
            backend.
        sheet: The sheet to read, when ``source`` is a workbook.
        ref: The range to read, when ``source`` is a workbook.
        out: A text stream to write to. Without one, the output is returned as a string.
        limits: What reading may cost, when ``source`` is a workbook. By default,
            ``ReadLimits()``.
        platform: Which Excel to show it as, when ``source`` is a workbook: ``"windows"`` (the
            default), ``"mac"`` or an ``xlformat.Platform``, imported from xlformat, as
            :func:`~sheetmosaic.read` takes it. A sheet is shown as the platform it was read with.
        regional_settings: The viewer's regional settings, when ``source`` is a workbook, as
            :func:`~sheetmosaic.read` takes them.
        picture_converter: Draws the pictures a browser does not draw, when ``source`` is a
            workbook, as :func:`~sheetmosaic.read` takes it.
        on_notice: Called with each notice, ``"ignore"``, or ``None`` for one warning.
        print_area: Show the sheet's print area instead of its used range, as Excel prints it:
            each of its ranges as a block of its own, in the file's order, a range of whole
            columns or rows cut to the used range. Blocks are separated by a blank line (an
            empty record in CSV and TSV); HTML draws them one below another on one page. A sheet
            without a print area is shown whole. Off by default: Excel's Normal view shows the
            whole sheet. Needs a workbook as ``source``, and no ``ref``.

    Returns:
        The output, or ``None`` when it was written to ``out``.

    Raises:
        ValueError: ``print_area`` with a ``ref``, or with a sheet as ``source``; a ``platform``
            or ``regional_settings`` other than the one a sheet given as ``source`` was read
            with.
    """
    backend = get_backend(to)
    reading = _reading(source, limits, platform, regional_settings, picture_converter)
    if print_area:
        blocks, problem = _print_area(source, backend, sheet, ref, reading)
    else:
        blocks, problem = [_laid_out(source, backend, sheet, ref, reading)], None
    buffer = io.StringIO() if out is None else None
    target = out if out is not None else buffer
    assert target is not None
    found = _write_blocks(backend, blocks, problem, target)
    deliver(found, on_notice, blocks[0].sheet.name, backend.name, 2)
    return buffer.getvalue() if buffer is not None else None


def _write_blocks(
    backend: Backend, blocks: list[RenderedSheet], problem: str | None, out: TextIO
) -> tuple[Notice, ...]:
    """Write one or more blocks of a sheet; their notices merged, with the print area's."""
    found = [n for block in blocks for n in _all_notices(block, backend)]
    if problem is not None:
        reason: Reason = "not_implemented" if "formula" in problem else "file"
        message = f"part of the print area is not shown: {problem}"
        found.append(
            Notice("print.area_unusable", "omitted", reason, message, blocks[0].sheet.name)
        )
    notices = merge(found)
    if len(blocks) > 1 and isinstance(backend, HTMLBackend):
        backend.render_blocks(blocks, out, notices)
    else:
        for k, block in enumerate(blocks):
            if k:
                out.write("\n")
            backend.render(block, out)
    return notices


def _print_area(
    source: str | os.PathLike[str] | IO[bytes] | Sheet | RenderedSheet,
    backend: Backend,
    sheet: str | None,
    ref: str | CellRange | None,
    reading: dict[str, Any],
) -> tuple[list[RenderedSheet], str | None]:
    """The print area's blocks, laid out, and why a part of it was left out."""
    if ref is not None:
        raise ValueError("print_area shows the print area; it takes no ref")
    if isinstance(source, (Sheet, RenderedSheet)):
        raise ValueError("print_area reads the workbook: pass a path or a binary file object")
    from sheetmosaic._read import Book

    with Book(source, **reading) as book:
        sheets, problem = book._print_area_sheets(sheet)
        if not sheets:  # nothing of any area is on the sheet: the sheet, empty
            sheets = (book.sheet(sheet),)
    return [s.layout(backend.mode) for s in sheets], problem


def notices(
    source: str | os.PathLike[str] | IO[bytes] | Sheet | RenderedSheet,
    to: str | Backend = "text",
    *,
    sheet: str | None = None,
    ref: str | CellRange | None = None,
    limits: ReadLimits | None = None,
    platform: str | xlformat.Platform | None = None,
    regional_settings: xlformat.RegionalSettings | None = None,
    picture_converter: PictureConverter | None = None,
) -> tuple[Notice, ...]:
    """What a render of ``source`` to ``to`` would leave out or approximate, without rendering.

    The reader's notices (what sheetmosaic does not read yet), the layout's (what every output
    approximates) and the output's own (what this output cannot show), in that order.

    Args:
        source: As for :func:`render`.
        to: A backend name or a backend.
        sheet: The sheet to read, when ``source`` is a workbook.
        ref: The range to read, when ``source`` is a workbook.
        limits: What reading may cost, when ``source`` is a workbook.
        platform: Which Excel to show it as, as for :func:`render`.
        regional_settings: The viewer's regional settings, as for :func:`render`.
        picture_converter: Draws the pictures a browser does not draw, as for :func:`render`:
            what a render with it would report.
    """
    backend = get_backend(to)
    reading = _reading(source, limits, platform, regional_settings, picture_converter)
    return _all_notices(_laid_out(source, backend, sheet, ref, reading), backend)


def _reading(
    source: object,
    limits: ReadLimits | None,
    platform: str | xlformat.Platform | None,
    regional_settings: xlformat.RegionalSettings | None,
    picture_converter: PictureConverter | None = None,
) -> dict[str, Any]:
    """The options to read ``source`` with; a sheet keeps the platform it was read with.

    Raises:
        ValueError: ``platform`` or ``regional_settings`` other than a given sheet's, or a
            ``picture_converter`` for a sheet already read.
    """
    from sheetmosaic._platform import regional, resolve

    shown = source.sheet if isinstance(source, RenderedSheet) else source
    if isinstance(shown, Sheet):
        given = resolve(platform) if platform is not None else shown.platform
        if given != shown.platform or (
            regional_settings is not None
            and regional(regional_settings, given) != shown.regional_settings
        ):
            raise ValueError(
                "a sheet is shown as the platform it was read with: pass platform= and "
                "regional_settings= to read()"
            )
        if picture_converter is not None:
            raise ValueError("a sheet's pictures are converted as it was read: pass "
                             "picture_converter= to read()")  # fmt: skip
        return {}
    chosen = resolve(platform)
    return {
        "limits": limits,
        "platform": chosen,
        "regional_settings": regional(regional_settings, chosen),
        "picture_converter": picture_converter,
    }


def _laid_out(
    source: str | os.PathLike[str] | IO[bytes] | Sheet | RenderedSheet,
    backend: Backend,
    sheet: str | None,
    ref: str | CellRange | None,
    reading: dict[str, Any],
) -> RenderedSheet:
    if isinstance(source, RenderedSheet):
        if source.mode == backend.mode:
            return source
        notes = source.extra.get("notes_option", "off")  # the notes it was laid out with
        return source.sheet.layout(backend.mode, notes=notes)
    if not isinstance(source, Sheet):
        from sheetmosaic._read import read

        source = read(source, sheet, ref=ref, **reading)
    return source.layout(backend.mode)


def _all_notices(rendered: RenderedSheet, backend: Backend) -> tuple[Notice, ...]:
    from sheetmosaic._census import declared_support, output_notices

    return rendered.notices + output_notices(
        rendered,
        backend.name,
        declared_support(backend),
        viewer_faces=getattr(backend, "fonts", None) == "none",
    )


__all__ = [
    "Backend",
    "DelimitedBackend",
    "HTMLBackend",
    "MarkdownBackend",
    "RichBackend",
    "TextBackend",
    "backend_names",
    "get_backend",
    "notices",
    "register_backend",
    "render",
]
