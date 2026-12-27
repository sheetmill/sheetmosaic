"""Capture suites as Excel capture jobs, and the suite files their results give.

    uv run python -m capture.job write GROUP JOB_ID OUT_DIR
    uv run python -m capture.job read GROUP JOB_DIR RESULT_DIR

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md
A group (``GROUPS``) is one workbook and the suites read from it. ``write`` makes the job folder:
the manifest (``job.json``) and the workbook in ``files/``, built as the suite's module builds it
for Excel for Mac, with its zip entries' times and document dates fixed, so that writing it again
gives the same bytes and the SHA-256 the result records. ``read`` checks the manifest's and the
input's SHA-256 against the result's and writes each suite's file in
``tests/captures/windows/`` in the schema of the Mac's, under a header naming the platform, the
Excel build and the job, with the result's ``header`` whole as one line of JSON
(``job_header``); the manifest is copied beside them, byte for byte, as ``<group>.job.json``.

Groups:

- ``regional_de``, ``regional_es``, ``regional_mx`` and ``regional_en``: ``capture/regional.py``'s
  workbooks, read by Excel in the region the job asks for (``region``; none is the machine's own,
  en-US), into ``regional_cells_<region>.tsv``, ``regional_charts_<region>.tsv`` and, but for
  ``en``, ``regional_window_<region>.tsv``. ``regional_es`` and ``regional_mx`` also read its
  workbooks of texts and pivot tables, into ``regional_texts_<region>.tsv`` and
  ``regional_pivots_<region>.tsv``, and ``regional_more_en`` reads those two alone, in the United
  States' region. ``charts_de``: the ``charts`` suite's workbooks whose labels hold decimals or
  dates, in Germany's region, into ``charts_de.tsv``. The version of the format that defines
  ``region``:
  https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md
- ``cells``: ``capture/cell_text.py``'s workbook (suites ``merge_width`` and ``error_width``),
  opened, and the text each cell shows at its width read (``read`` of ``text``, one cell at a
  time), as the Mac's ``string value`` reads it.
- ``borders_fills``: the windows of the screen suites ``borders`` and ``fills``, a workbook each,
  built as the Mac's run builds them (the suite's ``fill`` and the two magenta markers). Each is
  opened, its cells' geometry and displayed fill read with the selection parked off the picture,
  and Excel's window captured at each of the suite's zooms (``view``, then ``capture_window``).
  ``read`` measures each picture with the suite's own ``measure``, as the Mac's ``read`` does, on
  a grid from the two markers at the picture's device pixels a point. The gridline's gray is
  measured in each picture (``capture.screen.run.gridline_gray``, on the control cell) and
  written in the file's header, so that what needs it uses the gray the picture shows.
- ``text_style``: the suite ``text_style``, a workbook a group (``text_style_<group>.xlsx``),
  captured at the group's zooms as ``text_steps`` is, with the displayed font and alignment read
  for every cell; the gray is measured on D1.
- ``shrink_fonts``: ``text_steps``'s group of that name alone, as ``text_steps`` captures its
  groups, read into ``tests/captures/windows/shrink_fonts.tsv`` (``text_steps``'s columns).
- ``fit_text``: ``capture/fit_text.py``'s window (``text_style``'s group ``fit``), as
  ``line_budget`` is captured, read into ``tests/captures/windows/fit_text.tsv``.
- ``charts``: ``capture/charts.py``'s committed workbooks (``tests/captures/charts/``), each
  chart read (``read_chart``) and the windows of its ``PICTURES`` captured, read into
  ``tests/captures/windows/charts.tsv`` (the Mac suite's parts).
- ``font_cut``: the suite ``font_cut``, a workbook a group (``font_cut_<group>.xlsx``, the
  theme groups' themes rewritten before the copy), at zoom 100, with the displayed font and its
  color read for every cell; Excel's standard font is in the result's header.
- ``font_faces``: ``font_cut``'s ``faces_*`` groups, as ``font_cut`` writes its groups, read
  into ``tests/captures/windows/font_faces.tsv``.
- ``font_aptos``: ``font_cut``'s group ``faces_aptos`` alone, read into
  ``tests/captures/windows/font_aptos.tsv``.
- ``merge_rows``: the suite ``merge_rows``'s workbook opened, and every case row's height and
  column A's font read from Excel (``read`` of ``row_height``, ``read_format`` of ``font.name``
  and ``font.size``), into ``tests/captures/windows/merge_rows.tsv`` (the suite's columns).
- ``line_budget``: ``text_style``'s group of that name alone, as ``text_style`` captures its
  groups, read into ``tests/captures/windows/line_budget.tsv`` (``text_style``'s columns).
- ``line_spaces``: the suite of that name, a window at zoom 100, read into
  ``tests/captures/windows/line_spaces.tsv`` (``text_style``'s columns).
- ``line_spaces_<session>``: the same texts in each of ``line_spaces.SESSIONS``, a job each, since
  the runner starts Excel for every job: after a first workbook, or in one that itself holds
  right-to-left text, into ``tests/captures/windows/line_spaces_<session>.tsv``.
- ``fitted_rows``: ``row_height_fitted``'s groups ``styled`` and ``scripts`` and the suite
  ``wrap_rows``, a workbook each, opened, and every case row's height and column A's font read
  (as ``merge_rows``), into ``tests/captures/windows/row_height_fitted.tsv`` (those groups'
  records, the Mac suite's columns) and ``tests/captures/windows/wrap_rows.tsv``.
- ``wrap_band``: the suite ``wrap_band``, a workbook a column width, opened, and every case
  row's height, column A's width (``column_width`` and ``width``) and column A's font read, into
  ``tests/captures/windows/wrap_band.tsv`` (the suite's columns).
- ``row_labels``: ``row_bottoms``' group ``labels``, as the Mac's run captures it, read into
  ``tests/captures/windows/row_labels.tsv`` (``row_bottoms``' columns).
- ``refit_rows``: the suite ``refit_rows``, as ``stored_rows``, into
  ``tests/captures/windows/refit_rows.tsv``.
- ``saved_rows``: the suite ``saved_rows``: the workbook opened and saved as a copy
  (``save_as``), whose rows ``read`` takes from the result's artifacts into
  ``tests/captures/windows/saved_rows.tsv``.
- ``stored_rows``: the suite ``stored_rows``, a workbook each, every case row's ``row_height``,
  ``height`` and ``top`` read, into ``tests/captures/windows/stored_rows.tsv``.
- ``wrap_steps``: the suite ``wrap_steps`` as ``wrap_band``, into
  ``tests/captures/windows/wrap_steps.tsv``.
- ``wrap_past_ascii``: the suite ``wrap_past_ascii`` as ``wrap_band``, into
  ``tests/captures/windows/wrap_past_ascii.tsv``.
- ``wrap_spaces``: the suite ``wrap_spaces`` as ``wrap_band``, into
  ``tests/captures/windows/wrap_spaces.tsv``.
- ``turned_blanks``: the suite ``turned_blanks``, opened, and every case row's height and column
  A's font read (as ``fitted_rows``), into ``tests/captures/windows/turned_blanks.tsv`` (the
  suite's columns).
- ``cf_bars``: the screen suite ``cf_bars``'s window, captured at zoom 100 as ``borders_fills``'
  windows are, measured with the suite's own code; the gray is measured on C2.
- ``cf_bars_ext``: the screen suite ``cf_bars_ext``'s window, as ``cf_bars``', its extension
  written into the workbook before the copy.
- ``cf_icons``: the screen suite ``cf_icons``'s window, as ``cf_bars``'.
- ``cf_icons_ext``: the screen suite ``cf_icons_ext``'s window, as ``cf_bars_ext``'.
- ``cf_icon_size``: the screen suite ``cf_icon_size``'s window, as ``cf_bars``'.
- ``cf_package``: the screen suite ``cf_package``'s window, as ``cf_bars``'.
- ``picture_place``: the screen suite ``picture_place``'s window, as ``cf_bars_ext``'.
- ``picture_content``: the screen suite ``picture_content``'s window, as ``cf_bars_ext``'.
- ``preset_shapes``: the screen suite ``preset_shapes``' six windows (every preset shape filled
  and outlined, at other adjust values, and the shaded ones in colors), as ``controls``'.
- ``slicers``: the screen suite ``slicers``' two windows, as ``preset_shapes``'.
- ``timelines``: the screen suite ``timelines``' two windows, as ``preset_shapes``'.
- ``slicer_styles``: the screen suite ``slicer_styles``' four windows, slicers and timelines in
  custom styles and naming a missing one, as ``preset_shapes``', into ``slicer_styles.tsv`` and
  ``timeline_styles.tsv``; a window Excel refuses is one row.
- ``pivot_formats``: the screen suite ``pivot_formats``' window, as ``pivot_styles``'.
- ``pivot_styles``: the screen suite ``pivot_styles``' four windows (pivot tables in built-in
  styles, forms and options), as ``controls``', with each cell's displayed format read.
- ``picture_metafile``: the screen suite ``picture_metafile``'s window (EMF pictures that wrap
  one bitmap), as ``picture_content``'s.
- ``picture_zoom``: the screen suite ``picture_zoom``'s window at zooms 100 and 200.
- ``sparklines``: the screen suite ``sparklines``' window, as ``cf_bars_ext``'.
- ``sparkline_reach``: the screen suite ``sparkline_reach``' two windows, as ``cf_bars_ext``'.
- ``shape_core``: the screen suite ``shape_core``'s window, as ``cf_bars_ext``'.
- ``chart_lines``: the screen suite ``chart_lines``' six windows, as ``cf_bars_ext``'.
- ``objects_reach``: the screen suite ``objects_reach``' two windows, as ``cf_bars_ext``'.
- ``shape_effects``: the screen suite ``shape_effects``' three windows, as ``cf_bars_ext``'.
- ``shape_text``: the screen suite ``shape_text``' two windows, as ``cf_bars_ext``'.
- ``shape_theme``: the screen suite ``shape_theme``' three windows, as ``cf_bars_ext``'.
- ``controls``: the screen suite ``controls``' seven windows, as ``cf_bars_ext``'.
- ``drawing_layers``: the screen suite ``drawing_layers``' three windows, one a workbook for each
  ``showObjects``, as ``cf_bars_ext``'.
- ``group_nesting``: the screen suite ``group_nesting``'s window, as ``drawing_layers``'.
- ``smartart``: the screen suite ``smartart``'s window: its six diagrams inserted
  (``add_smartart``), the workbook saved as a copy and the copy opened in its place before the
  view; ``read`` keeps the copy as ``tests/files/excel_smartart.xlsx`` (without the personal
  items Excel saves), then measures the picture against it.
- ``note_marks``: the screen suite ``note_marks``'s window at zooms 100 and 200.
- ``note_boxes``: the screen suite ``note_boxes``'s window, as ``cf_bars_ext``'.
- ``empty_styles``: the screen suite ``empty_styles``'s window, as ``cf_bars``'; the gray is
  measured on C4.
- ``cf_rules``: the suite ``cf_rules``'s workbook opened, and every value cell's displayed fill
  and font color (``read_format`` with ``display``) and its text (``read`` of ``text``) read,
  into ``tests/captures/windows/cf_rules.tsv`` (the suite's columns).
- ``cf_scales``: the suite ``cf_scales``'s workbook opened, and every value cell's displayed fill
  and pattern and its text read, into ``tests/captures/windows/cf_scales.tsv``.
- ``cf_stacking``: the suite ``cf_stacking``'s workbook opened, and every case cell's displayed
  fill, font, horizontal alignment and borders (``read_format`` with ``display``) and its text
  read, into ``tests/captures/windows/cf_stacking.tsv`` (the suite's columns and the borders).
- ``text_steps``: the suite ``text_steps``, a workbook a group (``text_steps_<group>.xlsx``, each
  under the group's Normal font), captured at zoom 100 as ``borders_fills``' windows are and
  measured with the suite's own code into one file; the gray is measured on D1 in each picture.
"""

from __future__ import annotations

import hashlib
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from capture import (
    borders,
    cell_text,
    cf_bars,
    cf_bars_ext,
    cf_icon_size,
    cf_icons,
    cf_icons_ext,
    cf_package,
    cf_rules,
    cf_scales,
    cf_stacking,
    chart_lines,
    charts,
    controls,
    drawing_layers,
    empty_styles,
    fills,
    fit_text,
    font_cut,
    group_nesting,
    line_spaces,
    merge_rows,
    note_boxes,
    note_marks,
    objects_reach,
    picture_content,
    picture_metafile,
    picture_place,
    picture_zoom,
    pivot_formats,
    pivot_styles,
    preset_shapes,
    refit_rows,
    regional,
    row_bottoms,
    row_height_fitted,
    saved_rows,
    shape_core,
    shape_effects,
    shape_text,
    shape_theme,
    slicer_styles,
    slicers,
    smartart,
    sparkline_reach,
    sparklines,
    stored_rows,
    text_steps,
    text_style,
    timelines,
    turned_blanks,
    wrap_band,
    wrap_past_ascii,
    wrap_rows,
    wrap_spaces,
    wrap_steps,
)

ROOT = Path(__file__).resolve().parents[1]
WINDOWS = ROOT / "tests" / "captures" / "windows"
FIXED_TIME = "2026-01-01T00:00:00Z"
ZIP_TIME = (1980, 1, 1, 0, 0, 0)
GROUPS = {
    "cells": ("merge_width", "error_width"),
    "borders_fills": ("borders", "fills"),
    "text_steps": ("text_steps",),
    "text_style": ("text_style",),
    "shrink_fonts": ("shrink_fonts",),
    "line_budget": ("line_budget",),
    "line_spaces": ("line_spaces",),
    **{line_spaces.suite_name(s): (line_spaces.suite_name(s),) for s in line_spaces.SESSIONS},
    "fit_text": ("fit_text",),
    "row_labels": ("row_labels",),
    "stored_rows": ("stored_rows",),
    "refit_rows": ("refit_rows",),
    "saved_rows": ("saved_rows",),
    "font_cut": ("font_cut",),
    "font_faces": ("font_faces",),
    "font_aptos": ("font_aptos",),
    "merge_rows": ("merge_rows",),
    "fitted_rows": ("row_height_fitted", "wrap_rows"),
    "wrap_band": ("wrap_band",),
    "wrap_steps": ("wrap_steps",),
    "wrap_past_ascii": ("wrap_past_ascii",),
    "wrap_spaces": ("wrap_spaces",),
    "turned_blanks": ("turned_blanks",),
    "cf_rules": ("cf_rules",),
    "cf_stacking": ("cf_stacking",),
    "cf_scales": ("cf_scales",),
    "charts": ("charts",),
    "charts_de": ("charts_de",),
    "regional_de": ("regional_cells_de", "regional_charts_de", "regional_window_de"),
    "regional_en": ("regional_cells_en", "regional_charts_en"),
    "regional_es": (
        "regional_cells_es",
        "regional_charts_es",
        "regional_window_es",
        "regional_texts_es",
        "regional_pivots_es",
    ),
    "regional_mx": (
        "regional_cells_mx",
        "regional_charts_mx",
        "regional_window_mx",
        "regional_texts_mx",
        "regional_pivots_mx",
    ),
    "regional_more_en": ("regional_texts_en", "regional_pivots_en"),
    "cf_bars": ("cf_bars",),
    "cf_bars_ext": ("cf_bars_ext",),
    "cf_icons": ("cf_icons",),
    "cf_icon_size": ("cf_icon_size",),
    "cf_icons_ext": ("cf_icons_ext",),
    "cf_package": ("cf_package",),
    "picture_place": ("picture_place",),
    "picture_content": ("picture_content",),
    "picture_metafile": ("picture_metafile",),
    "pivot_styles": ("pivot_styles",),
    "pivot_formats": ("pivot_formats",),
    "slicers": ("slicers",),
    "timelines": ("timelines",),
    "slicer_styles": ("slicer_styles", "timeline_styles"),
    "preset_shapes": ("preset_shapes",),
    "picture_zoom": ("picture_zoom",),
    "drawing_layers": ("drawing_layers",),
    "group_nesting": ("group_nesting",),
    "smartart": ("smartart",),
    "sparklines": ("sparklines",),
    "sparkline_reach": ("sparkline_reach",),
    "shape_core": ("shape_core",),
    "chart_lines": ("chart_lines",),
    "objects_reach": ("objects_reach",),
    "shape_effects": ("shape_effects",),
    "shape_text": ("shape_text",),
    "shape_theme": ("shape_theme",),
    "controls": ("controls",),
    "note_marks": ("note_marks",),
    "note_boxes": ("note_boxes",),
    "empty_styles": ("empty_styles",),
}
FITTED_GROUPS = ("styled", "scripts")
"""``row_height_fitted``'s groups in the job ``fitted_rows``."""
PURPOSES = {
    "cells": "sheetmosaic capture group cells: the text Excel shows in merged cells and for "
    "error values at set column widths (suites merge_width and error_width)",
    "borders_fills": "sheetmosaic capture group borders_fills: window pictures of each border "
    "line style and each pattern fill at zoom 100 and 200 (suites borders and fills)",
    "text_steps": "sheetmosaic capture group text_steps: window pictures of indents under seven "
    "Normal fonts and of shrink to fit by single characters, at zoom 100 (suite text_steps)",
    "shrink_fonts": "sheetmosaic capture group shrink_fonts: window pictures of shrink to fit "
    "under cell fonts the group text_steps does not hold, at zoom 100 (text_steps' group "
    "shrink_fonts)",
    "font_cut": "sheetmosaic capture group font_cut: window pictures of cells whose fonts lie "
    "past the workbook's font table's cut, under other themes and Normal fonts, at zoom 100 "
    "(suite font_cut)",
    "font_faces": "sheetmosaic capture group font_faces: window pictures of cells past the font "
    "table's cut beside reference cells in five faces, under two Normal fonts, at zoom 100 "
    "(font_cut's faces groups)",
    "font_aptos": "sheetmosaic capture group font_aptos: window pictures of cells past the font "
    "table's cut beside reference cells, under an Aptos Narrow theme and Normal font, at zoom "
    "100 (font_cut's group faces_aptos)",
    "merge_rows": "sheetmosaic capture group merge_rows: the heights Excel fits to rows around "
    "merges across rows, and the font it applies in each merge, read from Excel.",
    "fitted_rows": "sheetmosaic capture group fitted_rows: the heights Excel fits to rows of "
    "superscript, subscript and accounting-underlined text and of wrapped, justified and "
    "distributed text of one to six lines, and the font it applies, read from Excel.",
    "wrap_band": "sheetmosaic capture group wrap_band: the heights Excel fits to rows of "
    "wrapped two-word texts whose width steps by one unit across the column's last pixels or "
    "points, at several column widths, with each column's width and the applied font, read "
    "from Excel.",
    "turned_blanks": "sheetmosaic capture group turned_blanks: the heights Excel fits to rows of "
    "turned numbers whose formats pad them (accounting zeros, ? digits, fractions) and of turned "
    "texts holding a tab, a line feed or a carriage return, read from Excel.",
    "wrap_steps": "sheetmosaic capture group wrap_steps: the heights Excel fits to rows of "
    "wrapped two-word texts across a column's last pixels or points, at columns placing "
    "autofit's later long-text steps and under a Courier 10 Normal font, with each column's "
    "width and the applied font, read from Excel.",
    "wrap_past_ascii": "sheetmosaic capture group wrap_past_ascii: the heights Excel fits to rows "
    "of wrapped texts ending in a character outside ASCII (an en dash, an ellipsis, a curly "
    "apostrophe) and of the same texts in ASCII, across a column's last pixels or points, with "
    "each column's width and the applied font, read from Excel.",
    "wrap_spaces": "sheetmosaic capture group wrap_spaces: the heights Excel fits, as it opens a "
    "workbook, to rows of three-word texts whose first two words end within a few pixels or points "
    "of their line's end, wrapped, shrunk to fit, indented, justified and distributed, with each "
    "column's width and the applied font, read from Excel.",
    "refit_rows": "sheetmosaic capture group refit_rows: the heights Excel lays out for rows "
    "storing a height without customHeight, below, at and above the height their cell fits, "
    'for a sheet as Excel for Mac saves it, for heights of 0 written as ht="0" and ht="", '
    "in sheets with a custom default height or zeroHeight, and for rows with spans and "
    "x14ac:dyDescent in a workbook of AppVersion 15.0300 under Arial 10, 11 and 8 Normal "
    "fonts, read from Excel.",
    "saved_rows": "sheetmosaic capture group saved_rows: a copy Excel saves of a workbook of one "
    "cell a row, rows without customHeight with and without a height and one with it, and a "
    "cell in a lower-case face name, kept with the results for the rows Excel writes.",
    "stored_rows": "sheetmosaic capture group stored_rows: the heights and tops Excel lays out for "
    "rows whose height a file stores in points, across the fractions of a pixel, as a row's ht "
    "with customHeight and without and as the sheet's defaultRowHeight, read from Excel.",
    "row_labels": "sheetmosaic capture group row_labels: a window picture at zoom 100 of text "
    "beside a merge across columns and beside empty cells styled angled, in rows of a fixed "
    "height, and of turned text, merged or not, in fitted rows (row_bottoms' group labels)",
    "line_budget": "sheetmosaic capture group line_budget: window pictures of two-word texts as "
    "wide as the cell less a few pixels, wrapped, justified and distributed, at zoom 100 "
    "(text_style's group line_budget)",
    "line_spaces": "sheetmosaic capture group line_spaces: window pictures at zoom 100 of wrapped "
    "words in rows of 62 points, for whether the space at a line's break counts in the lines "
    "Excel draws (suite line_spaces)",
    **{
        line_spaces.suite_name(s): f"sheetmosaic capture group line_spaces_{s}: the texts of group "
        "line_spaces in a session of Excel that opened another workbook first, or in a workbook "
        "that itself holds right-to-left text, for whether either changes the lines Excel draws "
        f"(suite line_spaces_{s})"
        for s in line_spaces.SESSIONS
    },
    "fit_text": "sheetmosaic capture group fit_text: a window picture at zoom 100 of a budget "
    "table in Aptos Narrow, notes in Times New Roman wrapped, and Calibri text with accents and "
    "Greek letters (suite fit_text, text_style's group fit)",
    "cf_package": "sheetmosaic capture group cf_package: a window picture at zoom 100 of "
    "conditional formats in Excel 2010's extension under other spellings of its URI and of a "
    "rule's id (suite cf_package)",
    "cf_rules": "sheetmosaic capture group cf_rules: the fill and font color Excel displays, and "
    "the text it shows, in cells under conditional formatting rules of every rule type, one "
    "rule a row drawing a red fill, read from Excel.",
    "cf_bars": "sheetmosaic capture group cf_bars: a window picture at zoom 100 of data bars over "
    "values of every kind, with their stops, lengths and colors varied (suite cf_bars)",
    "cf_bars_ext": "sheetmosaic capture group cf_bars_ext: a window picture at zoom 100 of data "
    "bars with Excel 2010's extension: solid and gradient fills, borders, negative values and "
    "their axis, and a bar that hides its value (suite cf_bars_ext)",
    "cf_icons": "sheetmosaic capture group cf_icons: a window picture at zoom 100 of icon sets, "
    "every 2007 set's icons, their thresholds and the text beside them (suite cf_icons)",
    "picture_place": "sheetmosaic capture group picture_place: a window picture at zoom 100 of "
    "pictures under each anchor kind, with offsets, over hidden rows and columns (suite "
    "picture_place)",
    "shape_theme": "sheetmosaic capture group shape_theme: window pictures at zoom 100 of shapes "
    "styled by the theme's fill, line and effect styles and of scheme colors with modifiers, under "
    "three themes (suite shape_theme)",
    "controls": "sheetmosaic capture group controls: window pictures at zoom 100 of form "
    "controls of each kind in each state at two sizes, with linked cells, over hidden rows, and "
    "with properties parts that disagree with their VML copies (suite controls)",
    "shape_text": "sheetmosaic capture group shape_text: window pictures at zoom 100 of text in "
    "shapes: anchors, alignments, insets, wrapping, overflow, paragraphs, vertical text, autofit "
    "and five fonts at two sizes (suite shape_text)",
    "shape_effects": "sheetmosaic capture group shape_effects: window pictures at zoom 100 of "
    "gradient fills, glow, inner shadows, reflections, soft edges and off-center path gradients "
    "(suite shape_effects)",
    "chart_lines": "sheetmosaic capture group chart_lines: window pictures at zoom 100 of 72 small "
    "charts whose gridlines and tick marks have a color each (suite chart_lines)",
    "objects_reach": "sheetmosaic capture group objects_reach: window pictures at zoom 100 of "
    "pictures and rectangles on a sheet of no value and past a sheet's values, over columns and "
    "rows of their own sizes (suite objects_reach)",
    "sparkline_reach": "sheetmosaic capture group sparkline_reach: window pictures at zoom 100 "
    "of a sparkline on a sheet of no value and one past the sheet's values (suite "
    "sparkline_reach)",
    "shape_core": "sheetmosaic capture group shape_core: a window picture at zoom 100 of shapes' "
    "geometry, fills, outlines, dashes, arrowheads and shadows, each role in a color of its own "
    "(suite shape_core)",
    "sparklines": "sheetmosaic capture group sparklines: a window picture at zoom 100 of line, "
    "column and win/loss sparklines with their points, axis, scales, empty cells, line weights "
    "and cell sizes varied, each role in a color of its own (suite sparklines)",
    "drawing_layers": "sheetmosaic capture group drawing_layers: window pictures at zoom 100 of "
    "shapes, pictures and groups overlapping in z-order, under each anchor kind, hidden, grouped, "
    "turned and flipped, in three workbooks, one for each showObjects (suite drawing_layers)",
    "smartart": "sheetmosaic capture group smartart: a window picture at zoom 100 of six SmartArt "
    "diagrams Excel inserts (Basic Block List, Basic Process, Basic Cycle, Organization Chart, "
    "Basic Venn, Alternating Picture Blocks), from the copy Excel saved and reopened "
    "(suite smartart)",
    "group_nesting": "sheetmosaic capture group group_nesting: a window picture at zoom 100 of "
    "groups nested up to three deep, turned, flipped and scaled at each level, a member turned in "
    "a group scaled unevenly, a child space off zero and a picture in a turned group (suite "
    "group_nesting)",
    "picture_content": "sheetmosaic capture group picture_content: a window picture at zoom 100 of "
    "what Excel draws inside a picture's box: formats, crop, rotation, flips, lines, z-order and "
    "alternate content (suite picture_content)",
    "preset_shapes": "sheetmosaic capture group preset_shapes: window pictures at zoom 100 of "
    "every preset shape, filled and outlined, at other adjust values, and the shaded ones in "
    "colors, gridlines shown (suite preset_shapes)",
    "timelines": "sheetmosaic capture group timelines: window pictures at zoom 100 of timelines "
    "in Excel's built-in timeline styles and showing years, quarters, months and days, a "
    "selection chosen (suite timelines)",
    "slicer_styles": "sheetmosaic capture group slicer_styles: window pictures at zoom 100 of "
    "slicers and timelines in custom styles of the workbook's own, each element set alone or all "
    "together, and a style name no style holds (suite slicer_styles)",
    "slicers": "sheetmosaic capture group slicers: window pictures at zoom 100 of slicers in "
    "Excel's built-in slicer styles and in one to three columns, an item in each state (suite "
    "slicers)",
    "pivot_formats": "sheetmosaic capture group pivot_formats: a window picture at zoom 100 of a "
    "pivot table whose own format and its cells' styles disagree, not refreshed on opening, with "
    "each cell's displayed format (suite pivot_formats)",
    "pivot_styles": "sheetmosaic capture group pivot_styles: window pictures at zoom 100 of pivot "
    "tables in built-in styles, in compact, outline and tabular form and with each style option, "
    "with each cell's displayed format (suite pivot_styles)",
    "picture_metafile": "sheetmosaic capture group picture_metafile: a window picture at zoom 100 "
    "of EMF pictures that wrap one bitmap, beside the same bitmap as a PNG: bitmap formats, the "
    "bitmap's place in the frame, clip rectangles and regions, scaling and mapping modes (suite "
    "picture_metafile)",
    "picture_zoom": "sheetmosaic capture group picture_zoom: window pictures at zooms 100 and 200 "
    "of pictures under each anchor kind, whether Excel scales them with the sheet (suite "
    "picture_zoom)",
    "note_marks": "sheetmosaic capture group note_marks: window pictures at zooms 100 and 200 of "
    "the marks of notes and threaded comments in cells (suite note_marks)",
    "note_boxes": "sheetmosaic capture group note_boxes: a window picture at zoom 100 of shown "
    "notes' boxes, in Excel's look and others, by anchor and style (suite note_boxes)",
    "empty_styles": "sheetmosaic capture group empty_styles: a window picture at zoom 100 of empty "
    "cells styled with one property each (wrap, alignment, a number format, a font) beside "
    "unstyled ones, with fills, borders and conditional formats true on a blank as controls "
    "(suite empty_styles)",
    "cf_icons_ext": "sheetmosaic capture group cf_icons_ext: a window picture at zoom 100 of "
    "the Excel 2010 extension's icon sets and of icons chosen one by one (suite cf_icons_ext)",
    "cf_icon_size": "sheetmosaic capture group cf_icon_size: a window picture at zoom 100 of an "
    "icon beside a number in fonts of 6 to 48 pt, rows of 12 to 60 pt, three faces and each "
    "alignment (suite cf_icon_size)",
    "charts_de": "sheetmosaic capture group charts_de: the workbooks of the group charts whose "
    "labels hold decimals or dates, read by Excel in Germany's region: each chart's boxes, scales "
    "and points, and window pictures (suite charts_de)",
    "regional_de": "sheetmosaic capture group regional_de: what Excel in Germany's region shows "
    "of number formats, conditional formats and charts, and one window picture at zoom 100 "
    "(suites regional_cells_de, regional_charts_de and regional_window_de)",
    "regional_es": "sheetmosaic capture group regional_es: what Excel in Spain's region shows of "
    "cells, charts and a window as group regional_de's, of conditional formats that compare "
    "Spanish words, and of pivot tables' cells",
    "regional_mx": "sheetmosaic capture group regional_mx: group regional_es in Mexico's region",
    "regional_more_en": "sheetmosaic capture group regional_more_en: the words' rules and the "
    "pivot tables' cells of group regional_es in Excel in the United States' region",
    "regional_en": "sheetmosaic capture group regional_en: the same cells and charts in Excel in "
    "the United States' region (suites regional_cells_en and regional_charts_en)",
    "charts": "sheetmosaic capture group charts: where Excel lays out charts, over texts "
    "and dates, with automatic layout or placed by hand (plot area, title, legend, axes and "
    "their scales, points and data labels), read from its chart object model, and window pictures "
    "of some of them (suite charts)",
    "cf_scales": "sheetmosaic capture group cf_scales: the fill Excel displays, and the text it "
    "shows, in cells under color scales of two and three colors with every kind of stop, read "
    "from Excel.",
    "cf_stacking": "sheetmosaic capture group cf_stacking: the format Excel displays, borders "
    "included, and the text it shows, in cells under several conditional formatting rules "
    "over their own formats and a table style, read from Excel.",
    "text_style": "sheetmosaic capture group text_style: window pictures of alignment, shrink to "
    "fit, underlines and font effects, wrapping and distributed text, at zoom 100 and 200 "
    "(suite text_style)",
}
REGION_OF = {
    "charts_de": "de",
    "regional_de": "de",
    "regional_en": "en",
    "regional_es": "es",
    "regional_mx": "mx",
    "regional_more_en": "en",
}
"""The groups that name the region Excel runs in (``regional.REGIONS``)."""
PARK = "AZ300"
"""The active cell while a window is captured: off every picture."""
SHEET = "Sheet"


@dataclass(frozen=True)
class Window:
    """One screen suite's window: how its workbook is filled, its cells and how it is measured."""

    suite: str
    fill: Callable[[Any], object]
    cells: tuple[str, ...]
    markers: tuple[str, str]
    zooms: tuple[int, ...]
    measure: Callable[[Any], list[dict[str, str]]]
    columns: tuple[str, ...]
    control: str
    """An unstyled cell above an unstyled one, whose bottom gridline gives the gray."""
    name: str = ""
    """The workbook's and its pictures' stem, by default the suite's: a suite of several windows
    names each."""
    display: tuple[str, ...] = ("interior.color", "interior.pattern")
    """The properties of the format Excel displays read for every cell (``DISPLAYED``)."""
    postprocess: Callable[[Path], None] | None = None
    """An edit of the saved workbook before it is copied into the job (``capture.screen.run``'s
    ``postprocess``)."""
    refused: Callable[[str], dict[str, str]] | None = None
    """The record of a window whose workbook Excel refuses, from Excel's message; without it a
    refusal ends the read."""
    setup: Callable[[], list[dict[str, Any]]] | None = None
    """Steps between ``open`` and the first view: what only Excel can add to the workbook."""
    titled: str = ""
    """The suite's name in its file's header, where the file's own name adds a region."""

    @property
    def stem(self) -> str:
        return self.name or self.suite


def _text_style_window(group: str, suite: str = "text_style") -> Window:
    return Window(
        suite,
        lambda ws: text_style.fill(ws, group),
        tuple(text_style._cells(text_style.cases(group))),
        ("B2", "J20"),
        text_style.ZOOMS[group],
        lambda cap: text_style.group_records(cap, group),
        text_style.COLUMNS,
        "D1",
        f"text_style_{group}",
        ("font.name", "font.size", "font.underline", "align.horizontal", "align.vertical"),
    )


def _line_spaces_window(session: str | None = None) -> Window:
    name = line_spaces.suite_name(session)
    return Window(
        name,
        (lambda ws: line_spaces.fill_session(ws, session)) if session else line_spaces.fill,
        tuple(text_style._cells(line_spaces.cases())),
        line_spaces.MARKERS,
        (100,),
        line_spaces.records,
        text_style.COLUMNS,
        "D1",
        name,
        ("font.name", "font.size", "font.underline", "align.horizontal", "align.vertical"),
    )


def _line_spaces_session(session: str) -> tuple[Window, ...]:
    """A session's workbooks in the order it opens them; the first of two gives no record."""
    texts = _line_spaces_window(session)
    word = line_spaces.first_word(session)
    if word is None:
        return (texts,)
    first = Window(
        texts.suite,
        lambda ws: line_spaces.put_word(ws, word),
        (line_spaces.WORD_CELL,),
        texts.markers,
        texts.zooms,
        lambda cap: [],
        texts.columns,
        texts.control,
        f"{texts.stem}_first",
    )
    return (first, texts)


def _font_cut_window(group: str, suite: str = "font_cut") -> Window:
    return Window(
        suite,
        lambda ws: font_cut.fill(ws, group),
        tuple(font_cut.references(group)),
        font_cut.MARKERS,
        font_cut.ZOOMS,
        lambda cap: font_cut.group_records(cap, group),
        font_cut.FIELDS,
        "D1",
        f"font_cut_{group}",
        ("font.name", "font.size", "font.color"),
        font_cut.postprocess(group),
    )


def _text_steps_window(group: str, suite: str = "text_steps") -> Window:
    return Window(
        suite,
        lambda ws: text_steps.fill(ws, group),
        tuple(text_steps.references(group)),
        text_steps.MARKERS[group],
        (100,),
        lambda cap: text_steps.group_records(cap, group),
        text_steps.COLUMNS,
        "D1",
        f"text_steps_{group}",
    )


WINDOWS_OF = {
    "controls": tuple(
        Window(
            "controls",
            controls.fill(window),
            (*controls.measured(window), "AK1"),
            controls.MARKERS,
            controls.ZOOMS,
            lambda cap, window=window: controls.measure(cap, window),
            controls.COLUMNS,
            "AK1",  # above AK2: no control in column AK
            name=f"controls_{window}",
            postprocess=controls.postprocess(window),
        )
        for window in controls.WINDOWS
    ),
    "shape_theme": tuple(
        Window(
            "shape_theme",
            shape_theme.fill(window),
            (*shape_theme.measured(), "AK1"),
            shape_theme.MARKERS,
            shape_theme.ZOOMS,
            lambda cap, window=window: shape_theme.measure(cap, window),
            shape_theme.COLUMNS,
            "AK1",  # above AK2: no object in column AK
            name=f"shape_theme_{window}",
            postprocess=shape_theme.postprocess(window),
        )
        for window in shape_theme.WINDOWS
    ),
    "shape_text": tuple(
        Window(
            "shape_text",
            shape_text.fill(window),
            (*shape_text.measured(window), "AK1"),
            shape_text.MARKERS,
            shape_text.ZOOMS,
            lambda cap, window=window: shape_text.measure(cap, window),
            shape_text.COLUMNS,
            "AK1",  # above AK2: no object in column AK
            name=f"shape_text_{window}",
            postprocess=shape_text.postprocess(window),
        )
        for window in shape_text.WINDOWS
    ),
    "shape_effects": tuple(
        Window(
            "shape_effects",
            shape_effects.fill(window),
            (*shape_effects.measured(window), "AL1"),
            shape_effects.MARKERS,
            shape_effects.ZOOMS,
            lambda cap, window=window: shape_effects.measure(cap, window),
            shape_effects.COLUMNS,
            "AL1",  # above AL2: no object in column AL
            name=f"shape_effects_{window}",
            postprocess=shape_effects.postprocess(window),
        )
        for window in shape_effects.WINDOWS
    ),
    "chart_lines": tuple(
        Window(
            "chart_lines",
            chart_lines.fill(window),
            tuple(chart_lines.measured()),
            chart_lines.MARKERS,
            chart_lines.ZOOMS,
            lambda cap, window=window: chart_lines.measure(cap, window),
            chart_lines.COLUMNS,
            chart_lines.CONTROL,
            name=f"chart_lines_{window}",
        )
        for window in chart_lines.WINDOWS
    ),
    "objects_reach": tuple(
        Window(
            "objects_reach",
            objects_reach.fill(window),
            (*objects_reach.REGION, "K1"),
            objects_reach.MARKERS,
            objects_reach.ZOOMS,
            lambda cap, window=window: objects_reach.measure(cap, window),
            objects_reach.COLUMNS,
            "K1",  # above K2: no value or object in column K's first rows
            name=f"objects_reach_{window}",
            postprocess=objects_reach.postprocess(window),
        )
        for window in objects_reach.WINDOWS
    ),
    "sparkline_reach": tuple(
        Window(
            "sparkline_reach",
            sparkline_reach.fill(window),
            (case.cell, "H1"),
            sparkline_reach.MARKERS,
            sparkline_reach.ZOOMS,
            lambda cap, window=window: sparkline_reach.measure(cap, window),
            sparkline_reach.COLUMNS,
            "H1",  # above H2: no value or sparkline in column H
            name=f"sparkline_reach_{window}",
            postprocess=sparkline_reach.postprocess(window),
        )
        for window, case in sparkline_reach.WINDOWS.items()
    ),
    "shape_core": (
        Window(
            "shape_core",
            shape_core.fill,
            (*shape_core.measured(), "D1"),
            shape_core.MARKERS,
            shape_core.ZOOMS,
            shape_core.measure,
            shape_core.COLUMNS,
            "D1",  # above D2: no shape reaches row 2
            postprocess=shape_core.postprocess,
        ),
    ),
    "sparklines": (
        Window(
            "sparklines",
            sparklines.fill,
            (*(case.cell for case in sparklines.CASES), "K1"),
            sparklines.MARKERS,
            sparklines.ZOOMS,
            sparklines.measure,
            sparklines.COLUMNS,
            "K1",  # above K2: no case lies in column K
            postprocess=sparklines.postprocess,
        ),
    ),
    "drawing_layers": tuple(
        Window(
            "drawing_layers",
            drawing_layers.fill,
            (*drawing_layers.measured(), "D1"),
            drawing_layers.MARKERS,
            drawing_layers.ZOOMS,
            lambda cap, window=window: drawing_layers.measure(cap, window),
            drawing_layers.COLUMNS,
            "D1",  # above D2: no object reaches row 2
            name=f"drawing_layers_{window}",
            postprocess=drawing_layers.postprocess(window),
        )
        for window in drawing_layers.WINDOWS
    ),
    "smartart": (
        Window(
            "smartart",
            smartart.fill,
            tuple(smartart.fill(None)),
            smartart.MARKERS,
            smartart.ZOOMS,
            smartart.measure,
            smartart.COLUMNS,
            smartart.CONTROL,
            name="smartart",
            setup=smartart.steps,
        ),
    ),
    "group_nesting": (
        Window(
            "group_nesting",
            group_nesting.fill,
            (*group_nesting.measured_layers(group_nesting.CASES), "AM1"),
            group_nesting.MARKERS,
            group_nesting.ZOOMS,
            group_nesting.measure,
            group_nesting.COLUMNS,
            "AM1",  # above AM2: no object reaches column AM
            name="group_nesting",
            postprocess=group_nesting.postprocess,
        ),
    ),
    "cf_package": tuple(
        Window(
            "cf_package",
            lambda ws, group=group: cf_package.fill(ws, group),
            (*(cell for _, cell, _ in cf_package.cases(group)), "C2"),
            cf_package.MARKERS,
            cf_package.ZOOMS,
            lambda cap, group=group: cf_package.measure(cap, group),
            cf_package.COLUMNS,
            "C2",
            name=f"cf_package_{group}",
            postprocess=cf_package.postprocess(group),
            refused=lambda message, group=group: cf_package.refused(group, message),
        )
        for group in cf_package.GROUPS
    ),
    "cf_icons": (
        Window(
            "cf_icons",
            cf_icons.fill,
            (*(cell for _, cell, _ in cf_icons.cases()), "C2"),
            cf_icons.MARKERS,
            cf_icons.ZOOMS,
            cf_icons.measure,
            cf_icons.COLUMNS,
            "C2",
        ),
    ),
    "picture_place": (
        Window(
            "picture_place",
            picture_place.fill,
            (*picture_place.measured(), "D1"),
            picture_place.MARKERS,
            picture_place.ZOOMS,
            picture_place.measure,
            picture_place.COLUMNS,
            "D1",  # above D2: every picture starts at row 3 or below (C2's edge is C3's picture's)
            postprocess=picture_place.postprocess,
        ),
    ),
    "picture_content": (
        Window(
            "picture_content",
            picture_content.fill,
            (*picture_content.measured(), "H1", "H2"),
            picture_content.MARKERS,
            picture_content.ZOOMS,
            picture_content.measure,
            picture_content.COLUMNS,
            "H1",
            postprocess=picture_content.postprocess,
        ),
    ),
    "preset_shapes": tuple(
        Window(
            "preset_shapes",
            preset_shapes.fill(window),
            ("A1", *preset_shapes.measured()),
            preset_shapes.MARKERS,
            preset_shapes.ZOOMS,
            lambda cap, window=window: preset_shapes.measure(cap, window),
            preset_shapes.COLUMNS,
            "A1",  # above and left of every shape
            name=f"preset_shapes_{window}",
            postprocess=preset_shapes.postprocess(window),
        )
        for window in preset_shapes.WINDOWS
    ),
    "slicers": tuple(
        Window(
            "slicers",
            slicers.fill(window),
            ("A1", *preset_shapes.measured()),
            slicers.MARKERS,
            slicers.ZOOMS,
            lambda cap, window=window: slicers.measure(cap, window),
            slicers.COLUMNS,
            "A1",  # above and left of every slicer
            name=f"slicers_{window}",
            postprocess=slicers.postprocess(window),
        )
        for window in slicers.WINDOWS
    ),
    "timelines": tuple(
        Window(
            "timelines",
            timelines.fill(window),
            ("A1", *preset_shapes.measured()),
            timelines.MARKERS,
            timelines.ZOOMS,
            lambda cap, window=window: timelines.measure(cap, window),
            timelines.COLUMNS,
            "A1",  # above and left of every timeline
            name=f"timelines_{window}",
            postprocess=timelines.postprocess(window),
        )
        for window in timelines.WINDOWS
    ),
    "slicer_styles": tuple(
        Window(
            slicer_styles.SUITES[slicer_styles.kind_of(window)],
            slicer_styles.fill(window),
            ("A1", *preset_shapes.measured()),
            slicer_styles.MARKERS,
            slicer_styles.ZOOMS,
            lambda cap, window=window: slicer_styles.measure(cap, window),
            (slicers if slicer_styles.kind_of(window) == "slicers" else timelines).COLUMNS,
            "A1",  # above and left of every slicer and timeline
            name=f"slicer_styles_{window}",
            postprocess=slicer_styles.postprocess(window),
            refused=lambda message, window=window: slicer_styles.refused(window, message),
        )
        for window in slicer_styles.WINDOWS
    ),
    "pivot_formats": (
        Window(
            "pivot_formats",
            pivot_formats.fill,
            (*pivot_formats.measured(), "H1"),
            pivot_formats.MARKERS,
            pivot_formats.ZOOMS,
            pivot_formats.measure,
            pivot_formats.COLUMNS,
            "H1",  # right of the table, above the second marker
            name="pivot_formats",
            display=(
                "interior.color",
                "interior.pattern",
                "font.color",
                "font.name",
                "font.underline",
                "font.bold",
                "font.italic",
                "font.strikethrough",
            ),
            postprocess=pivot_formats.postprocess,
        ),
    ),
    "pivot_styles": tuple(
        Window(
            "pivot_styles",
            pivot_styles.fill(window),
            (*pivot_styles.measured(window), "AA1"),
            pivot_styles.MARKERS,
            pivot_styles.ZOOMS,
            lambda cap, window=window: pivot_styles.measure(cap, window),
            pivot_styles.COLUMNS,
            "AA1",  # past every table
            name=f"pivot_styles_{window}",
            display=(
                "interior.color",
                "interior.pattern",
                "font.color",
                "font.name",
                "font.underline",
                "font.bold",
                "font.italic",
                "font.strikethrough",
            ),
            postprocess=pivot_styles.postprocess(window),
        )
        for window in pivot_styles.WINDOWS
    ),
    "picture_metafile": (
        Window(
            "picture_metafile",
            picture_metafile.fill,
            (*picture_metafile.measured(), "H1", "H2"),
            picture_metafile.MARKERS,
            picture_metafile.ZOOMS,
            picture_metafile.measure,
            picture_metafile.COLUMNS,
            "H1",
            postprocess=picture_metafile.postprocess,
        ),
    ),
    "picture_zoom": (
        Window(
            "picture_zoom",
            picture_zoom.fill,
            (*picture_zoom.measured(), "B1"),
            picture_zoom.MARKERS,
            picture_zoom.ZOOMS,
            picture_zoom.measure,
            picture_zoom.COLUMNS,
            "B1",
            postprocess=picture_zoom.postprocess,
        ),
    ),
    "note_marks": (
        Window(
            "note_marks",
            note_marks.fill,
            (*note_marks.measured(), "B1"),
            note_marks.MARKERS,
            note_marks.ZOOMS,
            note_marks.measure,
            note_marks.COLUMNS,
            "B1",
            postprocess=note_marks.postprocess,
        ),
    ),
    "note_boxes": (
        Window(
            "note_boxes",
            note_boxes.fill,
            (*note_boxes.measured(), "J1"),
            note_boxes.MARKERS,
            note_boxes.ZOOMS,
            note_boxes.measure,
            note_boxes.COLUMNS,
            "J1",
            postprocess=note_boxes.postprocess,
        ),
    ),
    "cf_icons_ext": (
        Window(
            "cf_icons_ext",
            cf_icons_ext.fill,
            (*(cell for _, cell, _ in cf_icons_ext.cases()), "C2"),
            cf_icons_ext.MARKERS,
            cf_icons_ext.ZOOMS,
            cf_icons_ext.measure,
            cf_icons_ext.COLUMNS,
            "C2",
            postprocess=cf_icons_ext.postprocess,
        ),
    ),
    "cf_icon_size": (
        Window(
            "cf_icon_size",
            cf_icon_size.fill,
            (*cf_icon_size.measured(), "C2"),
            cf_icon_size.MARKERS,
            cf_icon_size.ZOOMS,
            cf_icon_size.measure,
            cf_icon_size.COLUMNS,
            "C2",
        ),
    ),
    "cf_bars": (
        Window(
            "cf_bars",
            cf_bars.fill,
            (*(cell for _, cell, _ in cf_bars.cases()), "C2"),
            cf_bars.MARKERS,
            cf_bars.ZOOMS,
            cf_bars.measure,
            cf_bars.COLUMNS,
            "C2",
        ),
    ),
    "cf_bars_ext": (
        Window(
            "cf_bars_ext",
            cf_bars_ext.fill,
            (*(cell for _, cell, _ in cf_bars_ext.cases()), "C2"),
            cf_bars_ext.MARKERS,
            cf_bars_ext.ZOOMS,
            cf_bars_ext.measure,
            cf_bars_ext.COLUMNS,
            "C2",
            postprocess=cf_bars_ext.postprocess,
        ),
    ),
    "borders_fills": (
        Window(
            "borders",
            borders.fill,
            tuple(borders.CELLS.values()),
            borders.MARKERS,
            borders.ZOOMS,
            borders.measure,
            borders.COLUMNS,
            borders.CELLS["none"],
        ),
        Window(
            "fills",
            fills.fill,
            tuple(cell for _, _, cell in fills.cases()),
            fills.MARKERS,
            fills.ZOOMS,
            fills.measure,
            fills.COLUMNS,
            next(c for p, s, c in fills.cases() if p == "none" and s == "bw"),
        ),
    ),
    "text_steps": tuple(
        _text_steps_window(group) for group in text_steps.GROUPS if group != "shrink_fonts"
    ),
    "shrink_fonts": (_text_steps_window("shrink_fonts", "shrink_fonts"),),
    "text_style": tuple(
        _text_style_window(group) for group in text_style.GROUPS if group != "line_budget"
    ),
    "line_budget": (_text_style_window("line_budget", "line_budget"),),
    "line_spaces": (_line_spaces_window(),),
    **{line_spaces.suite_name(s): _line_spaces_session(s) for s in line_spaces.SESSIONS},
    "fit_text": (_text_style_window(fit_text.GROUP, "fit_text"),),
    "row_labels": (
        Window(
            "row_labels",
            lambda ws: row_bottoms.fill(ws, "labels"),
            tuple(row_bottoms.references("labels")),
            row_bottoms.MARKERS["labels"],
            (100,),
            lambda cap: row_bottoms.group_records(cap, "labels"),
            row_bottoms.COLUMNS,
            "D1",
            "row_bottoms_labels",
        ),
    ),
    "font_cut": tuple(
        _font_cut_window(group) for group in font_cut.GROUPS if group not in font_cut.FACES
    ),
    "font_faces": tuple(
        _font_cut_window(group, "font_faces") for group in ("faces_calibri", "faces_times")
    ),
    "font_aptos": (_font_cut_window("faces_aptos", "font_aptos"),),
    "empty_styles": (
        Window(
            "empty_styles",
            empty_styles.fill,
            empty_styles.measured(),
            empty_styles.MARKERS,
            empty_styles.ZOOMS,
            empty_styles.measure,
            empty_styles.COLUMNS,
            "C4",
        ),
    ),
}
DISPLAYED = {
    "interior.color": "display.fill",
    "interior.pattern": "display.pattern",
    "font.name": "display.font_name",
    "font.color": "display.font_color",
    "font.size": "display.font_size",
    "font.underline": "display.underline",
    "font.bold": "display.bold",
    "font.italic": "display.italic",
    "font.strikethrough": "display.strike",
    "align.horizontal": "display.h_align",
    "align.vertical": "display.v_align",
}
"""Each displayed property's key in the Mac's reads."""


def fixed_copy(raw: Path, path: Path) -> None:
    """``raw`` rewritten to ``path`` with fixed zip times and document dates."""
    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(path, "w") as out:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "docProps/core.xml":
                text = re.sub(
                    r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(<)",
                    rf"\g<1>{FIXED_TIME}\2",
                    data.decode("utf-8"),
                )
                data = text.encode("utf-8")
            entry = zipfile.ZipInfo(info.filename, date_time=ZIP_TIME)
            entry.compress_type = zipfile.ZIP_DEFLATED
            entry.external_attr = 0o600 << 16
            out.writestr(entry, data)


def _cells_workbook(files: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        raw = cell_text.build(Path(tmp) / "raw.xlsx")
        fixed_copy(raw, files / "cell_text.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, spec in enumerate(cell_text.specs()):
        steps.append({"op": "read", "id": f"text_{k}", "range": spec, "props": ["text"]})
    return {"file": "cell_text.xlsx", "steps": steps}


def _bounds(cells: list[str]) -> str:
    """``A1:<last column><last row>`` over ``cells``."""
    from openpyxl.utils.cell import (
        column_index_from_string,
        coordinate_from_string,
        get_column_letter,
    )

    found = [coordinate_from_string(c) for c in cells]
    last_column = max(column_index_from_string(letter) for letter, _ in found)
    return f"A1:{get_column_letter(last_column)}{max(row for _, row in found)}"


def _window_workbook(window: Window, files: Path) -> dict[str, Any]:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill

    from capture.screen.window import MARKER

    name = f"{window.stem}.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / name
        wb = Workbook()
        window.fill(wb.active)
        for cell in window.markers:
            wb.active[cell].fill = PatternFill("solid", fgColor="FF" + MARKER)
        wb.save(raw)
        if window.postprocess is not None:
            window.postprocess(raw)
        fixed_copy(raw, files / name)
    span = f"{SHEET}!{_bounds([*window.markers, *window.cells])}"
    park = {"op": "view", "sheet": SHEET, "select": f"{SHEET}!{PARK}"}
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        *(window.setup() if window.setup is not None else ()),
        {**park, "zoom": window.zooms[0], "scroll_row": 1, "scroll_column": 1},
        {"op": "read", "id": "geometry", "range": span,
         "props": ["left", "top", "width", "height", "text"]},
        {"op": "read_format", "id": "display", "range": span,
         "props": list(window.display), "display": True},
    ]  # fmt: skip
    for zoom in window.zooms:
        steps.append({**park, "id": f"view_z{zoom}", "zoom": zoom, "scroll_row": 1,
                      "scroll_column": 1})  # fmt: skip
        steps.append({"op": "capture_window", "id": f"shot_z{zoom}",
                      "name": f"{window.stem}_z{zoom}.png"})  # fmt: skip
    steps.append({"op": "close", "save": False})
    return {"file": name, "steps": steps}


def _regional_window(region: str) -> Window:
    window = _text_style_window(regional.GROUP, f"regional_window_{region}")
    return replace(window, name=Path(regional.WINDOW_FILE).stem, titled="regional_window")


def _regional_more(files: Path) -> list[dict[str, Any]]:
    """The regional suite's words under rules, and its pivot tables' cells."""
    with tempfile.TemporaryDirectory() as tmp:
        for raw in regional.build(Path(tmp)):
            if raw.name in (regional.TEXTS_FILE, regional.PIVOTS_FILE):
                fixed_copy(raw, files / raw.name)
    cells = [cell for _, cell in regional.text_cells()]
    return [
        {"file": regional.TEXTS_FILE, "steps": [
            {"op": "open"},
            {"op": "read_format", "id": "display", "range": f"Sheet!{cells[0]}:{cells[-1]}",
             "props": ["interior.color"], "display": True},
            {"op": "close", "save": False},
        ]},
        {"file": regional.PIVOTS_FILE, "steps": [
            {"op": "open"},
            {"op": "read", "id": "text", "range": f"Pivots!{regional.PIVOT_AREA}",
             "props": ["text"]},
            {"op": "close", "save": False},
        ]},
    ]  # fmt: skip


def _read_regional_more(
    group: str, outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    region = REGION_OF[group]
    _, lines = _job_lines(group, outcome, manifest_doc, "read text, read_format display")

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    grid = _results(by_file[regional.TEXTS_FILE])["display"]["cells"]
    listed = [cell for _, cell in regional.text_cells()]
    left, top = coordinate_from_string(listed[0])
    fills = {}
    for cell in listed:
        column, row = coordinate_from_string(cell)
        found = grid[row - top][column_index_from_string(column) - column_index_from_string(left)]
        fills[cell] = (_shown("interior.color", found["interior.color"]).replace(" ", ""), "")
    head = [*lines, f"# region: {regional.REGIONS[region]}"]
    paths = [folder / f"regional_{name}_{region}.tsv" for name in ("texts", "pivots")]
    regional.write_texts(paths[0], head, fills)
    texts = _results(by_file[regional.PIVOTS_FILE])["text"]["text"]
    flat = [str(text or "") for row in texts for text in row]
    regional.write_pivots(paths[1], head, dict(zip(regional.pivot_cells(), flat, strict=True)))
    return paths


def _regional_workbooks(files: Path, region: str) -> list[dict[str, Any]]:
    """``capture/regional.py``'s cells and charts, and outside the United States its window."""
    with tempfile.TemporaryDirectory() as tmp:
        for raw in regional.build(Path(tmp)):
            if raw.name in (regional.CELLS, regional.CHARTS_FILE, regional.OBJECTS_FILE):
                fixed_copy(raw, files / raw.name)
    sheet = regional.SHEET
    first, last = len(regional.FORMATS) + 4, regional.row_of(regional.RULES[-1])
    books = [
        {"file": regional.CELLS, "steps": [
            {"op": "open"},
            {"op": "read", "id": "text", "range": f"{sheet}!B2:AD{last}", "props": ["text"]},
            {"op": "read_format", "id": "display", "range": f"{sheet}!B{first}:AD{last}",
             "props": ["interior.color"], "display": True},
            {"op": "close", "save": False},
        ]},
    ]  # fmt: skip
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, chart in enumerate(regional.CHARTS):
        steps.append({"op": "read_chart", "id": chart.name, "sheet": f"c{k}", "chart": "Chart 1"})
    for k, chart in enumerate(regional.CHARTS):
        steps.append({"op": "view", "sheet": f"c{k}", "select": f"c{k}!A1", "zoom": 100,
                      "scroll_row": 1, "scroll_column": 1})  # fmt: skip
        steps.append({"op": "capture_window", "id": f"shot_{chart.name}",
                      "name": f"{chart.name}.png"})  # fmt: skip
    steps.append({"op": "close", "save": False})
    books.append({"file": regional.CHARTS_FILE, "steps": steps})
    if region != "en":
        books.append(_window_workbook(_regional_window(region), files))
    books.append({"file": regional.OBJECTS_FILE, "steps": [
        {"op": "open"},
        {"op": "view", "sheet": "Sheet", "select": "Sheet!A1", "zoom": 100, "scroll_row": 1,
         "scroll_column": 1},
        {"op": "capture_window", "id": "shot", "name": "regional_objects.png"},
        {"op": "close", "save": False},
    ]})  # fmt: skip
    return books


def _read_regional(
    group: str, outcome: dict[str, Any], manifest_doc: dict[str, Any], result: Path, folder: Path
) -> list[Path]:
    from openpyxl.utils.cell import get_column_letter

    region = REGION_OF[group]
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    found: dict[tuple[str, str], str] = {}
    results = _results(by_file[regional.CELLS])
    for r, row in enumerate(results["text"]["text"], 2):
        for c, text in enumerate(row, 2):
            shown = re.sub(r"[\t\r\n]", " ", str(text or ""))
            found[(f"{get_column_letter(c)}{r}", "geometry.text")] = shown
    for r, row in enumerate(results["display"]["cells"], len(regional.FORMATS) + 4):
        for c, cell in enumerate(row, 2):
            fill = _shown("interior.color", cell["interior.color"])
            found[(f"{get_column_letter(c)}{r}", "display.fill")] = fill
    _, lines = _job_lines(group, outcome, manifest_doc, "read text, read_format display")
    head = [*lines, f"# region: {regional.REGIONS[region]}"]
    paths = [folder / f"regional_cells_{region}.tsv", folder / f"regional_charts_{region}.tsv"]
    regional.write_cells(paths[0], head, found)
    rows: list[tuple[str, str, str]] = []
    for name, read in _results(by_file[regional.CHARTS_FILE]).items():
        if not name.startswith("shot_"):
            rows.extend(charts.windows_rows(name, read or {}))
    charts.write_parts(paths[1], head, rows, regional.CHARTS_SUITE, regional.CHARTS_SOURCE)
    _keep_pictures(result, regional.BUILD_DIR / f"windows_{region}")
    if region != "en":
        window = _regional_window(region)
        paths += _read_windows(group, outcome, manifest_doc, result, folder, (window,))
    return paths


def _keep_pictures(result: Path, pictures: Path) -> None:
    pictures.mkdir(parents=True, exist_ok=True)
    for png in result.rglob("*.png"):
        shutil.copyfile(png, pictures / png.name)


def _cf_rules_workbook(files: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        raw = cf_rules.build(Path(tmp) / cf_rules.WORKBOOK)
        fixed_copy(raw, files / cf_rules.WORKBOOK)
    span = cf_rules.box()
    return {
        "file": cf_rules.WORKBOOK,
        "steps": [
            {"op": "open"},
            {"op": "read_format", "id": "display", "range": span,
             "props": ["interior.color", "font.color"], "display": True},
            {"op": "read", "id": "text", "range": span, "props": ["text"]},
        ],
    }  # fmt: skip


def _read_cf_rules(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``cf_rules.tsv`` in the Mac suite's columns, from the displayed fill, color and text."""
    from openpyxl.utils.cell import get_column_letter

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    results = _results(by_file[cf_rules.WORKBOOK])
    cells, texts = results["display"]["cells"], results["text"]["text"]
    found: dict[tuple[str, str], str] = {}
    for r, row in enumerate(cells):
        for c, cell in enumerate(row):
            name = f"{get_column_letter(cf_rules.FIRST + c)}{cf_rules.TOP + r}"
            found[(name, "display.fill")] = _shown("interior.color", cell["interior.color"])
            found[(name, "display.font_color")] = _shown("font.color", cell["font.color"])
            text = str(texts[r][c] or "")
            found[(name, "geometry.text")] = re.sub(r"[\t\r\n]", " ", text)
    _, lines = _job_lines("cf_rules", outcome, manifest_doc, "read_format display (capture job)")
    path = folder / "cf_rules.tsv"
    cf_rules.write_records(path, list(lines), cf_rules.records(found))
    return [path]


def _cf_scales_workbook(files: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        raw = cf_scales.build(Path(tmp) / cf_scales.WORKBOOK)
        fixed_copy(raw, files / cf_scales.WORKBOOK)
    span = cf_scales.box()
    return {
        "file": cf_scales.WORKBOOK,
        "steps": [
            {"op": "open"},
            {"op": "read_format", "id": "display", "range": span,
             "props": ["interior.color", "interior.pattern"], "display": True},
            {"op": "read", "id": "text", "range": span, "props": ["text"]},
        ],
    }  # fmt: skip


def _read_charts(
    group: str, outcome: dict[str, Any], manifest_doc: dict[str, Any], result: Path, folder: Path
) -> list[Path]:
    """``charts.tsv`` in the Mac suite's parts, from each ``read_chart``; a chart Excel did not read
    is a part ``error`` with the step's message. The window pictures go to the build folder."""
    rows: list[tuple[str, str, str]] = []
    dated = {c.name for c in charts.cases() if c.group in charts.DATED}
    for workbook in outcome["workbooks"]:
        for step in workbook.get("steps", []):
            if step.get("op") != "read_chart":
                continue
            if step.get("status") != "ok":
                message = re.sub(r"[\t\r\n]", " ", str(step.get("error")))[:300]
                rows.append((step["id"], "error", f"ERR {message}"))
                continue
            points = charts.DATED_POINTS if step["id"] in dated else None
            rows.extend(charts.windows_rows(step["id"], step.get("result") or {}, points))
    _keep_pictures(result, charts.BUILD_DIR / ("windows" if group == "charts" else "windows_de"))
    _, lines = _job_lines(group, outcome, manifest_doc, "read_chart (capture job)")
    if group in REGION_OF:
        lines = (*lines, f"# region: {regional.REGIONS[REGION_OF[group]]}")
    path = folder / f"{group}.tsv"
    charts.write_parts(path, list(lines), rows)
    return [path]


def _read_cf_scales(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``cf_scales.tsv`` in the Mac suite's columns, from the displayed fill and text."""
    from openpyxl.utils.cell import get_column_letter

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    results = _results(by_file[cf_scales.WORKBOOK])
    cells, texts = results["display"]["cells"], results["text"]["text"]
    found: dict[tuple[str, str], str] = {}
    for r, row in enumerate(cells):
        for c, cell in enumerate(row):
            name = f"{get_column_letter(cf_scales.FIRST + c)}{cf_scales.TOP + r}"
            found[(name, "display.fill")] = _shown("interior.color", cell["interior.color"])
            found[(name, "display.pattern")] = _shown("interior.pattern", cell["interior.pattern"])
            found[(name, "geometry.text")] = re.sub(r"[\t\r\n]", " ", str(texts[r][c] or ""))
    _, lines = _job_lines("cf_scales", outcome, manifest_doc, "read_format display (capture job)")
    path = folder / "cf_scales.tsv"
    cf_scales.write_records(path, list(lines), cf_scales.records(found))
    return [path]


STACKING_PROPS = {
    "interior.color": "fill",
    "interior.pattern": "pattern",
    "font.color": "font_color",
    "font.bold": "bold",
    "font.italic": "italic",
    "font.underline": "underline",
    "font.strikethrough": "strike",
    "font.name": "font_name",
    "font.size": "font_size",
    "align.horizontal": "h_align",
    **{
        f"borders.{edge}.{part}": f"border_{edge}_{part}"
        for edge in cf_stacking.EDGES
        for part in ("line_style", "weight", "color")
    },
}
"""``cf_stacking``'s displayed properties, read on Windows, and their columns."""


def _stacking_box() -> str:
    last = max(int(re.sub(r"[A-Z]+", "", cell)) for _, _, cell in cf_stacking.cells())
    return f"B{cf_stacking.TOP}:C{last}"


def _cf_stacking_workbook(files: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        raw = cf_stacking.build(Path(tmp) / cf_stacking.WORKBOOK)
        fixed_copy(raw, files / cf_stacking.WORKBOOK)
    span = _stacking_box()
    return {
        "file": cf_stacking.WORKBOOK,
        "steps": [
            {"op": "open"},
            {"op": "read_format", "id": "display", "range": span,
             "props": list(STACKING_PROPS), "display": True},
            {"op": "read", "id": "text", "range": span, "props": ["text"]},
        ],
    }  # fmt: skip


def _stacking_value(prop: str, value: Any) -> str:
    """A displayed property as the Mac's reads write it where they can: ``true``/``false``,
    colors ``r,g,b``; the rest as Windows returns them (Excel's constants)."""
    if isinstance(value, bool):
        return "true" if value else "false"
    if prop.endswith("color") and value is not None:
        return _shown("font.color", value)
    return _shown(prop, value) if value is not None else ""


def _read_cf_stacking(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``cf_stacking.tsv`` in the Mac suite's columns, borders added, from the displayed reads."""
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    results = _results(by_file[cf_stacking.WORKBOOK])
    cells, texts = results["display"]["cells"], results["text"]["text"]
    found = []
    for group, name, cell in cf_stacking.cells():
        letters, row = coordinate_from_string(cell)
        r, c = row - cf_stacking.TOP, column_index_from_string(letters) - 2
        record = {"group": group, "case": name, "cell": cell}
        for prop, column in STACKING_PROPS.items():
            record[column] = _stacking_value(prop, cells[r][c].get(prop))
        record["text"] = re.sub(r"[\t\r\n]", " ", str(texts[r][c] or ""))
        found.append(record)
    _, lines = _job_lines("cf_stacking", outcome, manifest_doc, "read_format display (capture job)")
    path = folder / "cf_stacking.tsv"
    cf_stacking.write_records(path, list(lines), found)
    return [path]


def _merge_rows_workbook(files: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        raw = merge_rows.build(Path(tmp))
        fixed_copy(raw, files / merge_rows.WORKBOOK)
    last = max(case.row for case in merge_rows.CASES)
    return {
        "file": merge_rows.WORKBOOK,
        "steps": [
            {"op": "open"},
            {"op": "read", "id": "heights", "range": f"A1:A{last}", "props": ["row_height"]},
            {"op": "read_format", "id": "fonts", "range": f"A1:A{last}",
             "props": ["font.name", "font.size"]},
        ],
    }  # fmt: skip


def _rows_workbook(name: str, last: int) -> dict[str, Any]:
    """Open ``name`` and read rows 1 to ``last``: each row's height and column A's font."""
    return {
        "file": name,
        "steps": [
            {"op": "open"},
            {"op": "read", "id": "heights", "range": f"A1:A{last}", "props": ["row_height"]},
            {"op": "read_format", "id": "fonts", "range": f"A1:A{last}",
             "props": ["font.name", "font.size"]},
        ],
    }  # fmt: skip


def _fitted_rows_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for group in FITTED_GROUPS:
            raw = row_height_fitted.build_one(group, Path(tmp))
            fixed_copy(raw, files / raw.name)
            books.append(_rows_workbook(raw.name, len(row_height_fitted.rows(group))))
        raw = wrap_rows.build(Path(tmp))
        fixed_copy(raw, files / wrap_rows.WORKBOOK)
        books.append(_rows_workbook(wrap_rows.WORKBOOK, len(wrap_rows.CASES)))
    return books


def _wrap_band_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for column in wrap_band.COLUMN_KEYS:
            raw = wrap_band.build_one(column, Path(tmp))
            fixed_copy(raw, files / raw.name)
            last = len(wrap_band.cases(column))
            books.append(
                {
                    "file": raw.name,
                    "steps": [
                        {"op": "open"},
                        {"op": "read", "id": "heights", "range": f"A1:A{last}",
                         "props": ["row_height", "column_width", "width"]},
                        {"op": "read_format", "id": "fonts", "range": f"A1:A{last}",
                         "props": ["font.name", "font.size"]},
                    ],
                }
            )  # fmt: skip
    return books


def _rows_widths_workbook(name: str, last: int) -> dict[str, Any]:
    """Open ``name`` and read rows 1 to ``last``: height, column A's width and font."""
    return {
        "file": name,
        "steps": [
            {"op": "open"},
            {"op": "read", "id": "heights", "range": f"A1:A{last}",
             "props": ["row_height", "column_width", "width"]},
            {"op": "read_format", "id": "fonts", "range": f"A1:A{last}",
             "props": ["font.name", "font.size"]},
        ],
    }  # fmt: skip


def _wrap_steps_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for column in wrap_steps.COLUMN_LIST:
            raw = wrap_steps.build_one(column, Path(tmp))
            fixed_copy(raw, files / raw.name)
            books.append(_rows_widths_workbook(raw.name, len(wrap_steps.cases(column))))
    return books


def _wrap_past_ascii_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for column in wrap_past_ascii.COLUMN_LIST:
            raw = wrap_past_ascii.build_one(column, Path(tmp))
            fixed_copy(raw, files / raw.name)
            books.append(_rows_widths_workbook(raw.name, len(wrap_past_ascii.cases(column))))
    return books


def _wrap_spaces_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for column in wrap_spaces.COLUMN_LIST:
            raw = wrap_spaces.build_one(column, Path(tmp))
            fixed_copy(raw, files / raw.name)
            books.append(_rows_widths_workbook(raw.name, len(wrap_spaces.cases(column))))
    return books


def _turned_blanks_workbook(files: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        fixed_copy(turned_blanks.build(Path(tmp)), files / turned_blanks.WORKBOOK)
    return _rows_workbook(turned_blanks.WORKBOOK, len(turned_blanks.CASES))


def _width_answer(workbook: dict[str, Any], name: str, count: int) -> list[str]:
    """``name``'s rows 1 to ``count`` as the suites' AppleScript answers them, widths included."""
    results = _results(workbook)
    heights = results["heights"]
    fonts = results["fonts"]["cells"]
    return [
        "\t".join(
            (
                name,
                str(row),
                str(fonts[row - 1][0]["font.name"]),
                f"{float(fonts[row - 1][0]['font.size']):g}",
                f"{float(heights['row_height'][row - 1][0]):g}",
                repr(float(heights["column_width"][row - 1][0])),
                repr(float(heights["width"][row - 1][0])),
            )
        )
        for row in range(1, count + 1)
    ]


def _stored_rows_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for form, stored in stored_rows.workbooks():
            raw = stored_rows.build_one(form, stored, Path(tmp))
            fixed_copy(raw, files / raw.name)
            last = len(stored_rows.cases(form, stored))
            books.append(
                {
                    "file": raw.name,
                    "steps": [
                        {"op": "open"},
                        {"op": "read", "id": "rows", "range": f"A1:A{last}",
                         "props": ["row_height", "height", "top"]},
                    ],
                }
            )  # fmt: skip
    return books


def _refit_rows_workbooks(files: Path) -> list[dict[str, Any]]:
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        for name, cases in refit_rows.CASES.items():
            raw = refit_rows.build_one(name, Path(tmp))
            fixed_copy(raw, files / raw.name)
            books.append(
                {
                    "file": raw.name,
                    "steps": [
                        {"op": "open"},
                        {"op": "read", "id": "rows", "range": f"A1:A{len(cases)}",
                         "props": ["row_height", "height", "top"]},
                    ],
                }
            )  # fmt: skip
    return books


SAVED_COPY = "saved_rows_copy.xlsx"
"""The name the job saves Excel's copy under (``save_as``), kept with the results."""


def _saved_rows_workbooks(files: Path) -> list[dict[str, Any]]:
    with tempfile.TemporaryDirectory() as tmp:
        raw = saved_rows.build(Path(tmp))
        fixed_copy(raw, files / raw.name)
    return [
        {
            "file": raw.name,
            "steps": [
                {"op": "open"},
                {"op": "save_as", "name": SAVED_COPY, "format": "xlsx"},
            ],
        }
    ]


def _keep_smartart(result: Path) -> None:
    """The copy Excel saved (the result's artifacts) kept as ``smartart.MADE``, scrubbed."""
    from capture.excel_saved import scrub

    copies = sorted(result.rglob(smartart.SAVED))
    if len(copies) != 1:
        raise ValueError(f"expected one {smartart.SAVED} in {result}, found {len(copies)}")
    scrub(copies[0], smartart.MADE)


def _read_saved_rows(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], result: Path, folder: Path
) -> list[Path]:
    """``saved_rows.tsv`` from the copy Excel for Windows saved (the result's artifacts)."""
    for workbook in outcome["workbooks"]:
        _results(workbook)  # every step ended ok
    copies = sorted(result.rglob(SAVED_COPY))
    if len(copies) != 1:
        raise ValueError(f"expected one {SAVED_COPY} in {result}, found {len(copies)}")
    _, lines = _job_lines("saved_rows", outcome, manifest_doc, "the rows of a copy Excel saved")
    path = folder / "saved_rows.tsv"
    saved_rows.write(copies[0], path, [*lines])
    return [path]


def _read_refit_rows(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    _, lines = _job_lines("refit_rows", outcome, manifest_doc, "read row_height (capture job)")
    found = []
    for name, cases in refit_rows.CASES.items():
        rows = _results(by_file[refit_rows.workbook_name(name)])["rows"]
        for k, case in enumerate(cases):
            values = [repr(float(rows[key][k][0])) for key in ("row_height", "height", "top")]
            found.append(refit_rows.record(case, *values))
    path = folder / "refit_rows.tsv"
    refit_rows.write_records([*lines, "# suite: refit_rows"], found, path)
    return [path]


def _read_stored_rows(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``stored_rows.tsv``: each case row's reported height, height and top, in points."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    _, lines = _job_lines("stored_rows", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "stored_rows.tsv"
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(lines) + "\n# suite: stored_rows\n")
        out.write("\t".join(stored_rows.COLUMNS) + "\n")
        for form, stored in stored_rows.workbooks():
            found = _results(by_file[stored_rows.workbook_name(form, stored)])["rows"]
            for k, case in enumerate(stored_rows.cases(form, stored)):
                values = [repr(float(found[key][k][0])) for key in ("row_height", "height", "top")]
                fields = [form, case.name, f"{case.stored:g}", str(case.row), *values]
                out.write("\t".join(fields) + "\n")
    return [path]


def _read_wrap_steps(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``wrap_steps.tsv`` in the Mac suite's columns."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    answer = []
    for column in wrap_steps.COLUMN_LIST:
        name = column.workbook
        answer += _width_answer(by_file[name], name, len(wrap_steps.cases(column)))
    _, found = wrap_steps.records("\n".join(answer))
    _, lines = _job_lines("wrap_steps", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "wrap_steps.tsv"
    wrap_steps.write_records([*lines, "# suite: wrap_steps"], found, path)
    return [path]


def _read_wrap_past_ascii(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``wrap_past_ascii.tsv`` in the Mac suite's columns."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    answer = []
    for column in wrap_past_ascii.COLUMN_LIST:
        name = column.workbook
        answer += _width_answer(by_file[name], name, len(wrap_past_ascii.cases(column)))
    _, found = wrap_past_ascii.records("\n".join(answer))
    _, lines = _job_lines("wrap_past_ascii", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "wrap_past_ascii.tsv"
    wrap_steps.write_records([*lines, "# suite: wrap_past_ascii"], found, path)
    return [path]


def _read_wrap_spaces(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``wrap_spaces.tsv`` in the Mac suite's columns."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    answer = []
    for column in wrap_spaces.COLUMN_LIST:
        name = column.workbook
        answer += _width_answer(by_file[name], name, len(wrap_spaces.cases(column)))
    _, found = wrap_spaces.records("\n".join(answer))
    _, lines = _job_lines("wrap_spaces", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "wrap_spaces.tsv"
    wrap_steps.write_records([*lines, "# suite: wrap_spaces"], found, path)
    return [path]


def _read_turned_blanks(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``turned_blanks.tsv`` in the Mac suite's columns."""
    (workbook,) = outcome["workbooks"]
    answer = _answer_lines(workbook, turned_blanks.WORKBOOK, len(turned_blanks.CASES))
    _, found = turned_blanks.records("\n".join(answer))
    _, lines = _job_lines("turned_blanks", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "turned_blanks.tsv"
    turned_blanks.write_records([*lines, "# suite: turned_blanks"], found, path)
    return [path]


def _read_wrap_band(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``wrap_band.tsv`` in the Mac suite's columns, from the answer lines its AppleScript gives."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    answer = []
    for column in wrap_band.COLUMN_KEYS:
        name = wrap_band.workbook_name(column)
        results = _results(by_file[name])
        heights = results["heights"]
        fonts = results["fonts"]["cells"]
        for row in range(1, len(wrap_band.cases(column)) + 1):
            font = fonts[row - 1][0]
            answer.append(
                "\t".join(
                    (
                        name,
                        str(row),
                        str(font["font.name"]),
                        f"{float(font['font.size']):g}",
                        f"{float(heights['row_height'][row - 1][0]):g}",
                        repr(float(heights["column_width"][row - 1][0])),
                        repr(float(heights["width"][row - 1][0])),
                    )
                )
            )
    _, found = wrap_band.records("\n".join(answer))
    _, lines = _job_lines("wrap_band", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "wrap_band.tsv"
    wrap_band.write_records([*lines, "# suite: wrap_band"], found, path)
    return [path]


def _answer_lines(workbook: dict[str, Any], name: str, count: int) -> list[str]:
    """``name``'s rows 1 to ``count`` as the Mac's AppleScript answers them."""
    results = _results(workbook)
    heights = results["heights"]["row_height"]
    fonts = results["fonts"]["cells"]
    return [
        "\t".join(
            (
                name,
                str(row),
                str(fonts[row - 1][0]["font.name"]),
                f"{float(fonts[row - 1][0]['font.size']):g}",
                f"{float(heights[row - 1][0]):g}",
            )
        )
        for row in range(1, count + 1)
    ]


def _read_fitted_rows(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``row_height_fitted.tsv`` (groups ``styled`` and ``scripts``) and ``wrap_rows.tsv``."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    _, lines = _job_lines("fitted_rows", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "row_height_fitted.tsv"
    columns = row_height_fitted.COLUMNS
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(lines) + "\n")
        out.write(f"# suite: row_height_fitted, groups {', '.join(FITTED_GROUPS)}\n")
        out.write("\t".join(columns) + "\n")
        for group in FITTED_GROUPS:
            name = row_height_fitted.workbook_name(group)
            cases = row_height_fitted.rows(group)
            answers = _answer_lines(by_file[name], name, len(cases))
            for (row, case), answer in zip(cases, answers, strict=True):
                _, _, applied_name, applied_size, height = answer.split("\t")
                record = {
                    "group": group,
                    "name": case.name,
                    "row": str(row),
                    "rotation": str(case.rotation),
                    "size": f"{case.size:g}",
                    "applied": f"{applied_name} {applied_size}",
                    "height": height,
                    "text": case.text,
                }
                out.write("\t".join(record[c] for c in columns) + "\n")
    answer = _answer_lines(by_file[wrap_rows.WORKBOOK], wrap_rows.WORKBOOK, len(wrap_rows.CASES))
    _, found = wrap_rows.records("\n".join(answer))
    wrapped = folder / "wrap_rows.tsv"
    with wrapped.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(lines) + "\n")
        out.write("# suite: wrap_rows\n" + "\t".join(wrap_rows.COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record[c] for c in wrap_rows.COLUMNS) + "\n")
    return [path, wrapped]


def _read_merge_rows(
    outcome: dict[str, Any], manifest_doc: dict[str, Any], folder: Path
) -> list[Path]:
    """``merge_rows.tsv`` in the Mac suite's columns: each case row's height and applied font."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    results = _results(by_file[merge_rows.WORKBOOK])
    heights = results["heights"]["row_height"]
    fonts = results["fonts"]["cells"]
    answer = []
    for case in merge_rows.CASES:
        font = fonts[case.row - 1][0]
        answer.append(
            "\t".join(
                (
                    merge_rows.WORKBOOK,
                    str(case.row),
                    str(font["font.name"]),
                    f"{float(font['font.size']):g}",
                    f"{float(heights[case.row - 1][0]):g}",
                )
            )
        )
    _, found = merge_rows.records("\n".join(answer))
    _, lines = _job_lines("merge_rows", outcome, manifest_doc, "read row_height (capture job)")
    path = folder / "merge_rows.tsv"
    with path.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(lines) + "\n")
        out.write("# suite: merge_rows\n" + "\t".join(merge_rows.COLUMNS) + "\n")
        for record in found:
            out.write("\t".join(record[c] for c in merge_rows.COLUMNS) + "\n")
    return [path]


def manifest(group: str, job_id: str, workbooks: list[dict[str, Any]]) -> dict[str, Any]:
    region = regional.REGIONS[REGION_OF[group]] if group in REGION_OF else "en-US"
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "sheetmosaic",
        "purpose": PURPOSES[group],
        **({"region": region} if region != "en-US" else {}),  # none: the machine's own, en-US
        "limits": {"job_seconds": 1800, "step_seconds": 600},
        "audit": False,
        "workbooks": workbooks,
    }


def write(group: str, job_id: str, out: Path) -> Path:
    """The job folder ``out/<job_id>``."""
    if group not in GROUPS:
        sys.exit(f"unknown group {group!r}; expected one of {', '.join(GROUPS)}")
    folder = out / job_id
    files = folder / "files"
    files.mkdir(parents=True)
    if group in WINDOWS_OF:
        books = [_window_workbook(w, files) for w in WINDOWS_OF[group]]
    elif group == "merge_rows":
        books = [_merge_rows_workbook(files)]
    elif group == "fitted_rows":
        books = _fitted_rows_workbooks(files)
    elif group == "wrap_band":
        books = _wrap_band_workbooks(files)
    elif group == "wrap_steps":
        books = _wrap_steps_workbooks(files)
    elif group == "wrap_past_ascii":
        books = _wrap_past_ascii_workbooks(files)
    elif group == "wrap_spaces":
        books = _wrap_spaces_workbooks(files)
    elif group == "turned_blanks":
        books = [_turned_blanks_workbook(files)]
    elif group == "stored_rows":
        books = _stored_rows_workbooks(files)
    elif group == "refit_rows":
        books = _refit_rows_workbooks(files)
    elif group == "saved_rows":
        books = _saved_rows_workbooks(files)
    elif group == "cf_rules":
        books = [_cf_rules_workbook(files)]
    elif group == "cf_stacking":
        books = [_cf_stacking_workbook(files)]
    elif group == "cf_scales":
        books = [_cf_scales_workbook(files)]
    elif group in ("regional_de", "regional_en"):
        books = _regional_workbooks(files, REGION_OF[group])
    elif group in ("regional_es", "regional_mx"):
        books = _regional_workbooks(files, REGION_OF[group]) + _regional_more(files)
    elif group == "regional_more_en":
        books = _regional_more(files)
    elif group in ("charts", "charts_de"):
        books = []
        for name, part in charts.workbooks() if group == "charts" else regional.chart_workbooks():
            shutil.copyfile(charts.FILES / name, files / name)
            books.append({"file": name, "steps": charts.windows_steps(name, part)})
    else:
        books = [_cells_workbook(files)]
    doc = manifest(group, job_id, books)
    (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _results(workbook: dict[str, Any]) -> dict[str, Any]:
    if workbook.get("status") != "ok":
        raise ValueError(f"{workbook.get('file')}: workbook status {workbook.get('status')!r}")
    found = {}
    for step in workbook["steps"]:
        if step.get("status") != "ok":
            raise ValueError(f"{workbook.get('file')}: step {step.get('op')}: {step.get('error')}")
        if "id" in step:
            found[step["id"]] = step.get("result")
    return found


def _shown(prop: str, value: Any) -> str:
    """A displayed property as the Mac's reads keep it: a color as ``r,g,b`` (Windows returns one
    number, red in the low byte), a size as a number, an enumeration as Windows' number; a
    property the cell holds several of (a rich-text cell's fonts), which Windows returns as
    nothing, as an empty field."""
    if value is None:
        return ""
    if prop in ("interior.color", "font.color"):
        v = int(value)
        return f"{v & 0xFF},{(v >> 8) & 0xFF},{(v >> 16) & 0xFF}"
    if prop == "font.name":
        return str(value)
    if prop == "font.size":
        return f"{float(value):g}"
    return str(int(value))


def _cell_rows(steps: dict[str, Any]) -> list[tuple[str, str, str]]:
    """The geometry and display reads as the Mac's run keeps them: ``(cell, property, value)``.

    Displayed properties are keyed as the Mac's (``DISPLAYED``); ``display.pattern``,
    ``display.underline``, ``display.h_align`` and ``display.v_align`` are Windows' numbers
    (``XlPattern``, ``XlUnderlineStyle``, ``XlHAlign``, ``XlVAlign``) as returned.
    """
    from openpyxl.utils.cell import get_column_letter

    geometry, display = steps["geometry"], steps["display"]
    rows: list[tuple[str, str, str]] = []
    for r in range(int(geometry["rows"])):
        for c in range(int(geometry["columns"])):
            name = f"{get_column_letter(c + 1)}{r + 1}"
            rows.extend(
                (name, f"geometry.{key}", repr(float(geometry[key][r][c])))
                for key in ("left", "top", "width", "height")
            )
            # as the Mac's run writes a read (write_tsv): a tab or line break as a space
            text = str(geometry["text"][r][c] or "")
            rows.append((name, "geometry.text", re.sub(r"[\t\r\n]", " ", text)))
            cell = display["cells"][r][c]
            rows.extend(
                (name, DISPLAYED[prop], _shown(prop, value))
                for prop, value in cell.items()
                if prop in DISPLAYED
            )
    return rows


def window_captures(window: Window, steps: dict[str, Any], artifacts: Path) -> list[Any]:
    """The window's ``Capture`` at each zoom, its gridline gray measured in the picture."""
    import dataclasses

    from capture.screen import png
    from capture.screen.run import Capture, _geometry, gridline_gray
    from capture.screen.window import locate, nominal_scale

    rows = _cell_rows(steps)
    geometry = _geometry(rows)
    found = []
    for zoom in window.zooms:
        seen, shot = steps[f"view_z{zoom}"], steps[f"shot_z{zoom}"]
        if float(seen["zoom"]) != zoom:
            raise ValueError(f"{window.suite}: zoom {seen['zoom']} where {zoom} was asked")
        display = float(shot["dpi"]) / 96
        image = png.read(artifacts / shot["artifact"])
        nominal = nominal_scale(zoom, display, "windows")
        grid, check = locate(
            image, geometry[window.markers[0]], geometry[window.markers[1]], nominal
        )
        # two markers: their scale must be the nominal one; one (the second below the window at
        # zoom 200): the grid is the first marker's at the nominal scale (CAPTURING.md)
        if check.get("scale") != "nominal" and float(str(check.get("nominal_off", 1))) > 0.01:
            raise ValueError(f"{window.suite} zoom {zoom}: the markers' scale is not nominal")
        cap = Capture(zoom, image, grid, check, geometry, rows, "windows")
        gray = gridline_gray(cap, window.control)
        if gray is None:
            raise ValueError(f"{window.suite} zoom {zoom}: no gridline gray at {window.control}")
        found.append(dataclasses.replace(cap, measured_gridline=gray))
    return found


def _job_lines(
    group: str, outcome: dict[str, Any], manifest_doc: dict[str, Any], method: str
) -> tuple[str, tuple[str, ...]]:
    header = outcome["header"]
    build = str(header.get("environment", {}).get("excel", {}).get("build", ""))
    lines = (
        "# platform: windows",
        f"# excel_build: {build}",
        f"# job: {group}.job.json",
        f"# job_id: {manifest_doc['job_id']}",
        f"# captured: {str(outcome.get('started', ''))[:10]}; method: {method}",
        f"# job_header: {json.dumps(header, sort_keys=True, ensure_ascii=False)}",
    )
    return build, lines


def _read_windows(
    group: str,
    outcome: dict[str, Any],
    manifest_doc: dict[str, Any],
    result: Path,
    folder: Path,
    listed: tuple[Window, ...] = (),
) -> list[Path]:
    """Each suite's file from ``listed``'s windows, by default the group's."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    suites: dict[str, list[Window]] = {}
    for window in listed or WINDOWS_OF[group]:
        suites.setdefault(window.suite, []).append(window)
    written = []
    for suite, windows in suites.items():
        records: list[dict[str, str]] = []
        grays, zooms = set(), {}
        for window in windows:
            book = by_file[f"{window.stem}.xlsx"]
            if book.get("status") == "refused" and window.refused is not None:
                error = book.get("error") or next(
                    (st.get("error") for st in book["steps"] if st.get("error")), {}
                )
                records.append(window.refused(str((error or {}).get("description", "refused"))))
                continue
            steps = _results(book)
            for cap in window_captures(window, steps, result / "artifacts"):
                grays.add("".join(f"{c:02X}" for c in cap.gridline))
                records += window.measure(cap)
            zooms.update(dict.fromkeys(window.zooms))
        if len(grays) > 1 or (not grays and not all(w.refused for w in windows)):
            raise ValueError(f"{suite}: the pictures show different gridline grays {grays}")
        _, lines = _job_lines(group, outcome, manifest_doc, "capture_window (capture job)")
        controls = ", ".join(dict.fromkeys(w.control for w in windows))
        columns = windows[0].columns
        path = folder / f"{suite}.tsv"
        with path.open("w", encoding="utf-8", newline="\n") as out:
            out.write("\n".join(lines) + "\n")
            out.write(f"# zooms: {','.join(str(z) for z in zooms)}\n")
            gray = grays.pop() if grays else ""
            out.write(f"# gridline: {gray} (measured: {controls}'s bottom edge)\n")
            out.write(f"# suite: {windows[0].titled or suite}\n" + "\t".join(columns) + "\n")
            for record in records:
                out.write("\t".join(record.get(c, "") for c in columns) + "\n")
        written.append(path)
    return written


def read(group: str, job: Path, result: Path, folder: Path = WINDOWS) -> list[Path]:
    """The suite files from a job folder and its result folder (``result.json``)."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        raise ValueError(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        raise ValueError("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            raise ValueError(f"the result's input {name} is not this job's")
    manifest_doc = json.loads((job / "job.json").read_text(encoding="utf-8"))
    folder.mkdir(parents=True, exist_ok=True)
    if group in WINDOWS_OF or group in (
        "merge_rows",
        "fitted_rows",
        "wrap_band",
        "wrap_steps",
        "wrap_past_ascii",
        "wrap_spaces",
        "turned_blanks",
        "stored_rows",
        "refit_rows",
        "saved_rows",
        "cf_rules",
        "cf_stacking",
        "cf_scales",
        "charts",
        "charts_de",
        "regional_de",
        "regional_en",
        "regional_es",
        "regional_mx",
        "regional_more_en",
    ):
        if group == "merge_rows":
            written = _read_merge_rows(outcome, manifest_doc, folder)
        elif group == "fitted_rows":
            written = _read_fitted_rows(outcome, manifest_doc, folder)
        elif group == "wrap_band":
            written = _read_wrap_band(outcome, manifest_doc, folder)
        elif group == "wrap_steps":
            written = _read_wrap_steps(outcome, manifest_doc, folder)
        elif group == "wrap_past_ascii":
            written = _read_wrap_past_ascii(outcome, manifest_doc, folder)
        elif group == "wrap_spaces":
            written = _read_wrap_spaces(outcome, manifest_doc, folder)
        elif group == "turned_blanks":
            written = _read_turned_blanks(outcome, manifest_doc, folder)
        elif group == "stored_rows":
            written = _read_stored_rows(outcome, manifest_doc, folder)
        elif group == "refit_rows":
            written = _read_refit_rows(outcome, manifest_doc, folder)
        elif group == "saved_rows":
            written = _read_saved_rows(outcome, manifest_doc, result, folder)
        elif group == "cf_rules":
            written = _read_cf_rules(outcome, manifest_doc, folder)
        elif group == "cf_stacking":
            written = _read_cf_stacking(outcome, manifest_doc, folder)
        elif group == "cf_scales":
            written = _read_cf_scales(outcome, manifest_doc, folder)
        elif group in ("charts", "charts_de"):
            written = _read_charts(group, outcome, manifest_doc, result, folder)
        elif group in ("regional_de", "regional_en", "regional_es", "regional_mx"):
            written = _read_regional(group, outcome, manifest_doc, result, folder)
            if group in ("regional_es", "regional_mx"):
                written += _read_regional_more(group, outcome, manifest_doc, folder)
        elif group == "regional_more_en":
            written = _read_regional_more(group, outcome, manifest_doc, folder)
        else:
            if group == "smartart":
                _keep_smartart(result)
            written = _read_windows(group, outcome, manifest_doc, result, folder)
        shutil.copyfile(job / "job.json", folder / f"{group}.job.json")
        return written
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    results = _results(by_file["cell_text.xlsx"])
    shown: dict[tuple[str, int, int], str] = {}
    for k, spec in enumerate(cell_text.specs()):
        for r, row in enumerate(results[f"text_{k}"]["text"], 1):
            for c, text in enumerate(row, 1):
                shown[(spec, r, c)] = str(text)
    build, lines = _job_lines(group, outcome, manifest_doc, "read text (capture job)")
    method = "\n".join(lines)
    written = cell_text.write_tsvs(shown, f"Excel {build} for Windows", method, folder)
    shutil.copyfile(job / "job.json", folder / f"{group}.job.json")
    return written


def main(argv: list[str]) -> int:
    if len(argv) == 4 and argv[0] == "write":
        print(write(argv[1], argv[2], Path(argv[3])))
        return 0
    if len(argv) == 4 and argv[0] == "read":
        for path in read(argv[1], Path(argv[2]), Path(argv[3])):
            print(path)
        return 0
    print(__doc__.split("\n\n")[1], file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
