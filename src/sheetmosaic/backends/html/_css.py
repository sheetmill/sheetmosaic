"""The page's stylesheet, and the bundled face's ``@font-face`` rules (``ARCHITECTURE.md`` §7.3)."""

from __future__ import annotations

import base64
import re
from collections.abc import Iterable, Mapping
from functools import cache
from importlib import resources

from sheetmosaic import _fit

_WEIGHTS = {  # the bundled face's styles: CSS weight and style
    "regular": ("400", "normal"),
    "bold": ("700", "normal"),
    "italic": ("400", "italic"),
    "bold_italic": ("700", "italic"),
}


@cache
def _data(name: str) -> str:
    return base64.b64encode(
        resources.files("sheetmosaic.fonts").joinpath(name).read_bytes()
    ).decode()


def font_faces(used: Iterable[tuple[str, str]], fonts: str, url: str) -> str:
    """The bundled face's ``@font-face`` rules for the styles and slices a page used.

    ``fonts="embed"`` embeds each slice used as a data URI, ``"link"`` links it under ``url``,
    either with its ``unicode-range``; ``"none"`` writes nothing. The ascent and
    descent overrides pin Calibri's vertical metrics (0.952 and 0.269 em) on every platform.
    """
    if fonts == "none":
        return ""
    rules = []
    for style, piece in sorted(set(used)):
        weight, slant = _WEIGHTS[style]
        name = f"sheetmosaic-sans-{style}-{piece}.woff2"
        if fonts == "link":
            source = f'url("{_quoted_url(url)}{name}") format("woff2")'
        else:
            source = f'url("data:font/woff2;base64,{_data(name)}") format("woff2")'
        ranges = ", ".join(f"U+{r}" for r in _fit.slice_ranges()[piece].split(","))
        extra = f" unicode-range: {ranges};"
        rules.append(
            f'@font-face {{ font-family: "{_fit.BUNDLED}"; src: {source}; font-weight: {weight}; '
            f"font-style: {slant}; ascent-override: 95.2%; descent-override: 26.9%; "
            f"line-gap-override: 0%;{extra} }}\n"
        )
    return "".join(rules)


def _quoted_url(url: str) -> str:
    """A caller's URL as the inside of a double-quoted CSS string in an HTML ``<style>``.

    ``<`` is written as its CSS escape: HTML ends the style sheet at ``</style``, inside a string
    too. So are line breaks, which would end the string.
    """
    quoted = url.replace("\\", "\\\\").replace('"', '\\"').replace("<", "\\3c ")
    return re.sub("[\n\r\f]", lambda m: f"\\{ord(m[0]):x} ", quoted)


def mapped_font_faces(mapping: Mapping[str, str] | None) -> str:
    """``@font-face`` rules for the font files a caller maps workbook faces to."""
    from sheetmosaic.backends.html._table import _FONT_FILE, _mapped_family

    rules = []
    for url in sorted(set((mapping or {}).values())):
        if url.lower().endswith(_FONT_FILE):
            family, source = _mapped_family(url), _quoted_url(url)
            rules.append(f'@font-face {{ font-family: "{family}"; src: url("{source}"); }}\n')
    return "".join(rules)


# Heading colors (§4.14, captured, headings_grid). Dark: paper 22, text 255, separators 86.
# Light: paper 247, separators 224,223,221 (next to the cells, where they fade in from the
# paper), text 94 (the darkest pixel of its anti-aliased glyphs).

# Calibri's and Carlito's vertical metrics in em: ascent and descent, and where the baseline
# sits in a 1 em line box (half the leading above the ascent).
_ASCENT, _DESCENT = 0.952, 0.269
_BASELINE = 0.8418

CSS = """\
.sheetmosaic {
  --sheetmosaic-paper: #ffffff;
  --sheetmosaic-ink: #000000;
  --sheetmosaic-grid: #d4d4d4;
  --sheetmosaic-heading-paper: #f7f7f7;
  --sheetmosaic-heading-ink: #5e5e5e;
  --sheetmosaic-heading-grid: #e0dfdd;
  position: relative; display: inline-block; vertical-align: top;
  background: var(--sheetmosaic-paper); color-scheme: light;
}
.sheetmosaic[data-color-scheme="dark"] {
  --sheetmosaic-heading-paper: #161616;
  --sheetmosaic-heading-ink: #ffffff;
  --sheetmosaic-heading-grid: #565656;
}
.sheetmosaic.sm-nogrid { --sheetmosaic-grid: transparent; }
.sheetmosaic table {
  table-layout: fixed; border-collapse: separate; border-spacing: 0;
  border-right: 1px solid var(--sheetmosaic-grid); border-bottom: 1px solid var(--sheetmosaic-grid);
  color: var(--sheetmosaic-ink);
}
.sheetmosaic td {
  padding: 0; box-sizing: border-box;
  border-left: 1px solid var(--sheetmosaic-grid); border-top: 1px solid var(--sheetmosaic-grid);
}
.sheetmosaic th {
  padding: 0; box-sizing: border-box; overflow: hidden; white-space: nowrap;
  font-size: calc(9pt * var(--sheetmosaic-zoom, 1)); font-weight: normal;
  text-align: center; vertical-align: middle;
  background: var(--sheetmosaic-heading-paper); color: var(--sheetmosaic-heading-ink);
  border-left: 1px solid var(--sheetmosaic-heading-grid);
  border-top: 1px solid var(--sheetmosaic-heading-grid);
}
.sheetmosaic .sm-crossed { border-left-color: transparent; }
.sheetmosaic .sm-clip { position: absolute; overflow: hidden; }
.sheetmosaic .sm-run {
  position: absolute; white-space: pre; line-height: 1;
  font-kerning: none; font-variant-ligatures: none; transform-origin: 0 0;
}
.sheetmosaic .sm-center { transform: translateX(-50%); }
.sheetmosaic .sm-rule { position: absolute; height: 1px; background: currentColor; }
.sheetmosaic .sm-rule.sm-double {
  height: 3px; box-sizing: border-box; background: none;
  border-top: 1px solid; border-bottom: 1px solid;
}
.sheetmosaic a { color: inherit; text-decoration: inherit; }
.sheetmosaic .sm-pictures { position: absolute; overflow: hidden; pointer-events: none; }
.sheetmosaic .sm-picture {
  position: absolute; display: block; max-width: none; max-height: none; margin: 0;
  pointer-events: auto;
}
.sheetmosaic .sm-placeholder { box-sizing: border-box; border: 1px solid #a6a6a6; }
.sheetmosaic .sm-notes { position: absolute; overflow: hidden; pointer-events: none; }
.sheetmosaic .sm-mark {
  position: absolute; display: block; max-width: none; margin: 0; image-rendering: pixelated;
}
.sheetmosaic .sm-note-box {
  position: absolute; box-sizing: border-box; overflow: hidden; border-style: solid;
  color: #000000; white-space: pre-wrap; overflow-wrap: break-word; line-height: 1.2;
  padding: calc(3.6pt * var(--sheetmosaic-zoom, 1)) calc(7.2pt * var(--sheetmosaic-zoom, 1));
}
.sheetmosaic .sm-note-line { position: absolute; height: 1px; transform-origin: 0 50%; }
.sheetmosaic .sm-note-cell { position: absolute; pointer-events: auto; }
.sheetmosaic .sm-hover .sm-hide { display: none; }
.sheetmosaic .sm-hover:hover .sm-hide { display: block; }
.sheetmosaic .sm-frame { position: absolute; overflow: hidden; }
.sheetmosaic .sm-shape { position: absolute; }
.sheetmosaic .sm-chart { position: absolute; }
.sheetmosaic .sm-shape svg { position: absolute; left: 0; top: 0; width: 100%; height: 100%; }
.sheetmosaic .sm-sparklines { position: absolute; left: 0; top: 0; width: 100%; height: 100%; }
.sheetmosaic .sm-image {
  position: absolute; display: block; max-width: none; max-height: none; margin: 0;
}
"""
"""The stylesheet every page and fragment carries."""
