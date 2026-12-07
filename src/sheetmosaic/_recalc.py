"""What a formula cell shows on opening: its cached value, or the one xlrecalc computes.

Excel's rule (``recalc_on_load="excel"``) and its two alternatives are xlrecalc's
(``ARCHITECTURE.md`` §5.7). A :class:`Recalc` belongs to one ``Book``. The book's own cell stream
passes through an ``xlrecalc.Loader`` as the reader streams each worksheet, so the engine is built
from the same reading of the file. The loader's ``opening`` answers which formulas Excel computes
on opening, from the workbook part and the formulas fed, or else from a formulas-only reading of
the worksheets not fed yet; it is asked only when a sheet read has formulas. Unless it answers
``"none"``, the engine is taken from the loader once per book and asked only for the formula cells
of the range read and the cells their arrays fill.
"""

from __future__ import annotations

import itertools
import os
import sys
import warnings
from collections.abc import Iterator
from types import FrameType
from typing import Literal

import xlformat
import xlio
import xlrecalc

from sheetmosaic import _cf_period
from sheetmosaic._model import CellKind, CellValue

RecalcOnLoad = Literal["excel", "full", "off"]
RECALC_ON_LOAD: tuple[RecalcOnLoad, ...] = ("excel", "full", "off")
RENAMED: dict[str, RecalcOnLoad] = {"always": "full", "never": "off"}
"""The earlier words, deprecated and to be removed in 1.0, and the word each is now."""
RecalcOnLoadArg = RecalcOnLoad | Literal["always", "never"]
"""What the public functions accept: the three words, and the earlier two until their removal in
1.0."""
_OLD = {new: old for old, new in RENAMED.items()}
_xlrecalc_words: bool | None = None
"""Whether the installed xlrecalc takes the new words; ``None`` until a loader is made."""
Opening = Literal["all", "some", "none"]

_EXACT = 2**53  # whole numbers below this are exact as floats
_EXTERNAL_LABEL = "external or 3-D reference"
KEPT = ("uncomputed", "kept")
"""The states of a cell whose value is the file's, as xlrecalc could not compute it."""


def recalc_mode(value: object) -> RecalcOnLoad:
    """``value`` if it is one of the three modes; an earlier word as the new one, with a warning.

    ``"always"`` is ``"full"`` and ``"never"`` is ``"off"``, deprecated and to be removed in 1.0: a
    ``DeprecationWarning`` names the new word, at the caller's line outside sheetmosaic.

    Raises:
        ValueError: It is neither.
    """
    if isinstance(value, str):
        for mode in RECALC_ON_LOAD:
            if value == mode:
                return mode
        new = RENAMED.get(value)
        if new is not None:
            warnings.warn(
                f'recalc_on_load="{value}" is deprecated and will be removed in 1.0: '
                f'use recalc_on_load="{new}"',
                DeprecationWarning,
                stacklevel=_outside(),
            )
            return new
    raise ValueError(f"recalc_on_load must be one of {RECALC_ON_LOAD}: {value!r}")


def _outside() -> int:
    """The ``stacklevel`` of the first frame outside sheetmosaic.

    For a warning issued by the function that calls this one.
    """
    package = os.path.dirname(os.path.abspath(__file__))
    frame: FrameType | None = sys._getframe(2)
    level = 2
    while frame is not None and os.path.abspath(frame.f_code.co_filename).startswith(package):
        frame, level = frame.f_back, level + 1
    return level


def _loader(book: xlio.Workbook, mode: RecalcOnLoad, **options: object) -> xlrecalc.Loader:
    """The xlrecalc loader for ``mode``, in the words the installed xlrecalc takes.

    An xlrecalc before the new words takes ``"always"`` and ``"never"``: the mode is given in
    them where it refuses the new ones (found on the first loader, then kept).
    """
    global _xlrecalc_words
    if _xlrecalc_words is False or mode == "excel":
        word = _OLD.get(mode, mode) if _xlrecalc_words is False else mode
        return xlrecalc.Loader(book, recalc_on_load=word, **options)  # type: ignore[arg-type]
    try:
        loader = xlrecalc.Loader(book, recalc_on_load=mode, **options)  # type: ignore[arg-type]
    except ValueError as error:
        if _xlrecalc_words is not None or "recalc_on_load" not in str(error):
            raise
        _xlrecalc_words = False
        return xlrecalc.Loader(book, recalc_on_load=_OLD[mode], **options)  # type: ignore[arg-type]
    _xlrecalc_words = True
    return loader


class Recalc:
    """Recalculation on opening for one book: the loader's answer, then the engine."""

    def __init__(
        self,
        mode: RecalcOnLoad,
        book: xlio.Workbook,
        platform: xlformat.Platform,
        regional_settings: xlformat.RegionalSettings,
    ) -> None:
        self.mode = mode
        self._answer: Opening | None = None
        self._loader: xlrecalc.Loader | None = None
        self._loaded: set[str] = set()
        self._engine: xlrecalc.Workbook | None = None
        self.error: str | None = None
        """Why recalculation cannot be done for this book (xlrecalc refused it), else ``None``."""
        try:
            self._loader = _loader(
                book,
                mode,
                platform=platform,
                regional_settings=regional_settings,
                now=_cf_period.now(),
            )
        except Exception as error:  # xlrecalc refuses what xlio read: report, keep cached values
            self.error = _reason(error)

    def cells(self, sheet: xlio.Sheet) -> Iterator[xlio.Cell]:
        """The worksheet's cells with their runs, through the loader the first time it is read.

        An error xlrecalc raises while recording ends the recording (recalculation cannot be
        done, :attr:`error`) and the rest of the sheet is read from xlio alone; an error of
        xlio's own is raised as it would be without the loader.
        """
        loader = self._loader
        if loader is None or self.error is not None or sheet.name in self._loaded:
            yield from sheet.cells(rich=True)
            return
        self._loaded.add(sheet.name)
        given = 0
        stream = loader.cells(sheet, rich=True)
        while True:
            try:
                cell = next(stream)
            except StopIteration:
                return
            except (xlio.PackageError, xlio.LimitError, MemoryError):
                raise
            except Exception as error:  # xlrecalc's recording failed: keep cached values
                self.error = _reason(error)
                yield from itertools.islice(sheet.cells(rich=True), given, None)
                return
            given += 1
            yield cell

    def answer(self) -> Opening | None:
        """Which formulas Excel computes on opening; ``None`` when it cannot be told.

        Asked once: the worksheets not fed yet have their formulas read for it, without their
        values, unless the workbook part settles it. It is asked even after a failure to
        record, so that a book whose cached values all stand is not reported. ``"none"`` lets
        the loader go, so the sheets read later are not recorded.
        """
        if self._answer is None and self._loader is not None:
            try:
                answer = self._loader.opening
            except (xlio.LimitError, MemoryError):
                raise
            except Exception as error:  # another sheet xlrecalc would read too
                answer = None
                self.error = self.error or _reason(error)
            if answer is None:  # also once the book is closed, which a reading book is not
                self.error = self.error or "xlrecalc could not read the workbook"
                self._loader = None
                return None
            self._answer = answer
            if answer == "none":
                self._loader = None  # nothing to compute: what it recorded is let go
        return self._answer

    def engine(self) -> xlrecalc.Workbook | None:
        """The engine, taken from the loader on first use; ``None`` when xlrecalc fails.

        It computes a cell when its value is asked for and reads only the sheets that cell's
        evaluation reaches; the loader stays, so that the sheets read later are recorded.
        """
        if self._engine is None and self.error is None and self._loader is not None:
            try:
                self._engine = self._loader.workbook()
            except Exception as error:
                self.error = _reason(error)
        return self._engine


def shown(value: object) -> tuple[CellValue, CellKind] | None:
    """An engine value as a sheetmosaic cell value and kind; ``None`` for a kind not shown."""
    if value is None:
        return None, "empty"
    if isinstance(value, xlrecalc.ErrorValue):  # the pair xlrecalc computed
        try:
            return xlformat.ExcelError(value.text, value.error_type), "error"
        except ValueError:
            return None
    if isinstance(value, bool):
        return value, "bool"
    if isinstance(value, float):
        if value.is_integer() and -_EXACT < value < _EXACT:
            return int(value), "number"
        return value, "number"
    if isinstance(value, int):
        return value, "number"
    if isinstance(value, str):
        return value, "text"
    return None


def why_not(status: xlrecalc.CellStatus) -> str:
    """Why xlrecalc did not compute a cell, for a notice's detail."""
    if status.error is not None:
        return f"an error inside xlrecalc ({status.error.splitlines()[0][:200]})"
    if status.labels:
        named = sorted(label for label in status.labels if label != _EXTERNAL_LABEL)
        if _EXTERNAL_LABEL in status.labels:
            named.append(_EXTERNAL_LABEL)
        return "; ".join(named)
    return "depends on a formula xlrecalc does not compute"


def _reason(error: BaseException) -> str:
    """A refusal's first line, without where the file lives."""
    return f"xlrecalc could not read the workbook: {str(error).splitlines()[0][:300]}"
