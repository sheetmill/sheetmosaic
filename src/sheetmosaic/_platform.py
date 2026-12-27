"""Which Excel a sheet is shown as: the platform and the regional settings, resolved.

``platform=`` takes ``"mac"``, ``"windows"`` or an :class:`xlformat.Platform`, as xlformat takes
it; ``regional_settings=`` an :class:`xlformat.RegionalSettings`, by default the platform's en-US
settings. Both come from xlformat, and sheetmosaic has no settings object of its own. The default
is Excel for Windows (``DEFAULT_PLATFORM``).

A caller's settings may leave fields unstated (``None``), and two that give the same output can
compare unequal. ``regional`` fills every field in where the settings enter, so nothing after it
compares, keeps or passes on settings with a field missing.

Text is measured where the layout measures it, deep in helpers that do not hold the sheet:
``measuring`` sets the platform for the length of a layout, and ``text_width`` measures with it.
"""

from __future__ import annotations

from collections.abc import Callable, Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from functools import lru_cache
from typing import TYPE_CHECKING, TypeAlias

import xlformat

if TYPE_CHECKING:
    from sheetmosaic._model import Font

PlatformLike: TypeAlias = str | xlformat.Platform | None

_NAMES = {"mac": xlformat.Platform.MAC, "windows": xlformat.Platform.WINDOWS}
DEFAULT_PLATFORM = xlformat.Platform.WINDOWS
"""The Excel a caller who names none gets: Excel for Windows at 96 dpi. Every default in sheetmosaic
(the API, the CLI, ``serve``, the model's fields) is this one."""
DEFAULT_PLATFORM_NAME = "windows"
"""``DEFAULT_PLATFORM``'s name, for the defaults that take a name."""
_MEASURING: ContextVar[xlformat.Platform] = ContextVar("measuring", default=DEFAULT_PLATFORM)


def resolve(platform: PlatformLike) -> xlformat.Platform:
    """The platform a name or an object gives; ``None`` is ``DEFAULT_PLATFORM``, Excel for Windows.

    Raises:
        ValueError: A name other than ``"mac"`` and ``"windows"``.
        TypeError: Neither a name nor an :class:`xlformat.Platform`.
    """
    if platform is None:
        return DEFAULT_PLATFORM
    if isinstance(platform, xlformat.Platform):
        return platform
    if isinstance(platform, str):
        try:
            return _NAMES[platform]
        except KeyError:
            raise ValueError(f"platform must be 'mac' or 'windows', not {platform!r}") from None
    raise TypeError(f"platform must be 'mac', 'windows' or an xlformat.Platform, not {platform!r}")


def regional(
    settings: xlformat.RegionalSettings | None, platform: xlformat.Platform
) -> xlformat.RegionalSettings:
    """The settings given, every field filled in as ``platform`` has it; by default en-US's.

    Raises:
        TypeError: Not an :class:`xlformat.RegionalSettings`.
    """
    if settings is None:
        if platform.name == "windows":
            return xlformat.RegionalSettings.EN_US_WINDOWS
        return xlformat.RegionalSettings.EN_US_MAC
    if isinstance(settings, xlformat.RegionalSettings):
        return settings.resolve(platform)
    raise TypeError(f"regional_settings must be an xlformat.RegionalSettings, not {settings!r}")


def plain_text(value: str | int | float | bool | None, settings: xlformat.RegionalSettings) -> str:
    """A stored value as text where no number format is known: a whole number without decimals.

    A string is shown as stored; ``TRUE`` and ``FALSE`` are the display language's (English).
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        return str(value).replace(".", settings.decimal_separator or ".")
    return str(value)


DEFAULT_REGIONAL_SETTINGS = regional(None, DEFAULT_PLATFORM)
"""The regional settings of a caller who names none: ``DEFAULT_PLATFORM``'s en-US settings."""


@contextmanager
def measuring(platform: xlformat.Platform) -> Iterator[None]:
    """Measure text as ``platform`` draws it until the block ends."""
    token = _MEASURING.set(platform)
    try:
        yield
    finally:
        _MEASURING.reset(token)


def current() -> xlformat.Platform:
    """The platform text is measured as: the layout's, or ``DEFAULT_PLATFORM`` outside one."""
    return _MEASURING.get()


def text_width(text: str, font: xlformat.Font | None) -> float:
    """``xlformat.text_width`` on the platform being measured."""
    return xlformat.text_width(text, font=font, platform=_MEASURING.get())


_PROBES: dict[str, Callable[[xlformat.Font, xlformat.Platform], object]] = {
    "text_width": lambda font, platform: xlformat.text_width("0", font=font, platform=platform),
    "text_insets": lambda font, platform: xlformat.text_insets(font, platform=platform),
    "row_metrics": lambda font, platform: xlformat.row_metrics(font, platform=platform),
    "vertical_metrics": lambda font, platform: xlformat.vertical_metrics(font, platform=platform),
    "rule_metrics": lambda font, platform: xlformat.rule_metrics(font, platform=platform),
}
"""The xlformat functions that take a font and measure only some families, each called at 11
points: the size every one of them covers."""


@lru_cache(maxsize=1024)
def covers(
    function: str,
    name: str,
    platform: xlformat.Platform,
    bold: bool = False,
    italic: bool = False,
) -> bool:
    """Whether xlformat's ``function`` measures the family ``name`` in a style on ``platform``.

    Asked of xlformat, so a family or style it adds is measured without a change here. A face
    may be measured in some styles only (on Windows, MS Sans Serif in its regular style). A face
    the platform does not have is measured in the face xlformat substitutes for it, in every
    function (on the Mac, MS Sans Serif as Times New Roman).
    """
    try:
        _PROBES[function](xlformat.Font(name, 11.0, bold, italic), platform)
    except LookupError:
        return False
    return True


_SNAKE_UNDERLINES = {
    "singleAccounting": "single_accounting",
    "doubleAccounting": "double_accounting",
}


def xlformat_underline(underline: str | None) -> str | None:
    """A model font's underline (the file's spelling, ``singleAccounting``) in xlformat's spelling.

    xlformat's ``Font`` takes the accounting underlines in snake case (``single_accounting``).
    """
    if underline is None:
        return None
    return _SNAKE_UNDERLINES.get(underline, underline)


UNMEASURED_CHARSETS = frozenset({2, 128})
"""A font's charsets for which xlformat's documentation of ``fallback_font`` names, on Windows, a
face it does not measure, whatever the name: symbol (2) and Shift-JIS (128). The function does not
take a charset."""


@lru_cache(maxsize=1024)
def drawn_face(
    name: str,
    bold: bool,
    italic: bool,
    family: int | None,
    charset: int | None,
    platform: xlformat.Platform,
) -> str | None:
    """The face xlformat measures a font's text in on ``platform``, or ``None``.

    The font's own name where xlformat measures it in the font's style. Otherwise the face
    ``xlformat.fallback_font`` names for it (by the style on the Mac and by the family value on
    Windows), where xlformat measures that face in the style.
    ``None`` where neither is measured, the font then measured as Calibri and reported
    (``font.no_metrics``): a style the face is not measured in, a fallback xlformat cannot name
    (italic on the Mac), and on Windows a symbol or Shift-JIS charset.
    """
    if covers("text_width", name, platform, bold, italic):
        return name
    if platform.name == "windows" and charset in UNMEASURED_CHARSETS:
        return None
    try:
        spec = xlformat.Font(name, 11.0, bold, italic, family=family)
        face = xlformat.fallback_font(spec, platform=platform)
    except LookupError:
        return None
    return face.name if covers("text_width", face.name, platform, bold, italic) else None


@lru_cache(maxsize=4096)
def lines_measured(
    face: str, size: float, bold: bool, italic: bool, platform: xlformat.Platform
) -> bool:
    """Whether xlformat has the lines (underline, strikethrough) of ``face`` in a style at ``size``.

    On Windows a style may have none (Arial bold italic), or none below ppem 12.
    """
    try:
        xlformat.rule_metrics(xlformat.Font(face, size, bold, italic), platform=platform)
    except LookupError:
        return False
    return True


@lru_cache(maxsize=4096)
def line_metrics(
    face: str, size: float, bold: bool, italic: bool, platform: xlformat.Platform
) -> xlformat.RuleMetrics | None:
    """The lines a cell in ``face`` and a style at ``size`` is drawn with.

    xlformat's for the face in its style where it has them (:func:`lines_measured`), else
    Calibri's in the style, as a face without lines is drawn, else Calibri's regular ones, which
    cover every size; ``None`` where xlformat has none of them. The layout reports a face drawn
    so (``font.no_metrics``, function ``rule_metrics``).
    """
    for name, b, i in ((face, bold, italic), ("Calibri", bold, italic), ("Calibri", False, False)):
        if lines_measured(name, size, b, i, platform):
            return xlformat.rule_metrics(xlformat.Font(name, size, b, i), platform=platform)
    return None


def font_face(font: Font, platform: xlformat.Platform) -> str | None:
    """:func:`drawn_face` of a model font."""
    return drawn_face(font.name, font.bold, font.italic, font.family, font.charset, platform)


@lru_cache(maxsize=1024)
def estimated(
    face: str, size: float, bold: bool, italic: bool, platform: xlformat.Platform
) -> bool:
    """Whether xlformat estimates the widths of ``face`` at ``size`` from its proportions.

    On Windows only, past 24 points, at a size it does not list as measured: its widths are then a
    pixel off in some glyphs (``xlformat.measured_fonts``).
    """
    if platform.name != "windows" or size <= 24:
        return False
    face = _substitutes(platform).get(face.casefold(), face)
    style = {(True, True): "bold_italic", (True, False): "bold", (False, True): "italic"}.get(
        (bold, italic), "regular"
    )
    return size not in _measured_sizes(platform).get((face.casefold(), style), ())


@lru_cache(maxsize=4)
def _substitutes(platform: xlformat.Platform) -> dict[str, str]:
    found = xlformat.font_substitutes(platform=platform)
    return {name.casefold(): face for name, face in found.items()}


@lru_cache(maxsize=4)
def _measured_sizes(platform: xlformat.Platform) -> dict[tuple[str, str], tuple[int, ...]]:
    return {
        (family.casefold(), style): sizes
        for family, styles in xlformat.measured_fonts(platform=platform).items()
        for style, sizes in styles.items()
    }


def metrics_face(font: Font, function: str, platform: xlformat.Platform) -> str:
    """The family to pass to xlformat's ``function`` for ``font``.

    The face its text is measured in (:func:`drawn_face`) where ``function`` measures that face
    in the font's style, else Calibri, at the same size, as the layout measures a face it lacks
    (§6.2).
    """
    face = font_face(font, platform)
    if face is None:
        return "Calibri"
    if function == "text_width" or covers(function, face, platform, font.bold, font.italic):
        return face
    return "Calibri"
