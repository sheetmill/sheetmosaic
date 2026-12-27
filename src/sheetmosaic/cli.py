"""The ``sheetmosaic`` command: ``sheetmosaic view book.xlsx`` and ``sheetmosaic serve FOLDER``."""

from __future__ import annotations

import argparse
import dataclasses
import importlib.util
import re
import sys
from collections.abc import Sequence
from typing import TextIO

import xlformat

from sheetmosaic._comment_model import NOTES_OPTIONS
from sheetmosaic._model import one_line
from sheetmosaic._notices import Notice, counts
from sheetmosaic._package import PackageError, ReadLimits
from sheetmosaic._platform import DEFAULT_PLATFORM_NAME
from sheetmosaic._read import Book
from sheetmosaic._read import open as open_book
from sheetmosaic._recalc import RECALC_ON_LOAD, RENAMED
from sheetmosaic._sheets import SheetInfo
from sheetmosaic._view_model import MAX_ZOOM, MIN_ZOOM
from sheetmosaic.backends import (
    Backend,
    HTMLBackend,
    RichBackend,
    TextBackend,
    _write_blocks,
    backend_names,
    get_backend,
)
from sheetmosaic.backends.html._workbook import render_workbook

SYSTEM = "system"
"""The ``--region`` that stands for the settings of the computer the command runs on."""


def main(argv: Sequence[str] | None = None) -> int:
    """Run the command line; returns the exit status."""
    parser = _parser()
    args = parser.parse_args(argv)
    if args.region == SYSTEM:
        try:
            args.region = xlformat.RegionalSettings.from_system()
        except (LookupError, ValueError) as error:
            _say(sys.stderr, f"sheetmosaic: {_no_system_region(error)}")
            return 2
    if args.command == "serve":
        return _serve(args, sys.stdout, sys.stderr)
    if args.command != "view":  # pragma: no cover - argparse requires a command
        parser.print_help()
        return 2
    return _view(args, sys.stdout, sys.stderr)


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheetmosaic", description="Show Excel workbooks the way Excel shows them."
    )
    commands = parser.add_subparsers(dest="command", required=True)
    view = commands.add_parser(
        "view",
        help="show one sheet",
        description="Show one sheet of a workbook, or with --all-sheets every sheet as one HTML "
        "page. On a terminal the output is styled with rich when it is installed; otherwise, and "
        "when piped, it is plain text. Unlike most command-line tools, this one does not follow "
        "the user's locale: it imitates Excel for Windows in the United States, on any computer, "
        "unless --region and --platform say otherwise.",
    )
    view.add_argument("file", help="the workbook, .xlsx or .xlsb")
    view.add_argument("-s", "--sheet", help="sheet name (default: the sheet Excel opens on)")
    view.add_argument("-r", "--ref", help="range to show, such as A1:H40 (default: used range)")
    view.add_argument(
        "-t", "--to", choices=backend_names(), help="output format (default: rich or text)"
    )
    view.add_argument("--column-headings", action="store_true", help="show column letters")
    view.add_argument("--row-headings", action="store_true", help="show row numbers")
    view.add_argument("--hidden", action="store_true", help="show hidden rows and columns")
    view.add_argument(
        "--print-area",
        action="store_true",
        help="show the print area, each of its ranges as a block, instead of the used range",
    )
    view.add_argument(
        "--page-breaks",
        action="store_true",
        help="mark manual page breaks, as page break preview does (-t html only)",
    )
    view.add_argument(
        "--zoom",
        type=int,
        metavar="PERCENT",
        help="zoom from 10 to 400 (-t html only; default: the zoom saved with the sheet)",
    )
    view.add_argument(
        "--fonts",
        choices=("embed", "link", "none"),
        help="the bundled face for faces viewers lack: embed it (default), link its files from "
        "the page's folder, or leave it out and name the workbook's faces (-t html only)",
    )
    view.add_argument(
        "--list",
        action="store_true",
        help="list the sheets and exit; a sheet that is not a visible worksheet says what it is",
    )
    view.add_argument(
        "--all-sheets",
        action="store_true",
        help="every sheet on one HTML page, with Excel's tabs (-t html only)",
    )
    view.add_argument(
        "--hidden-sheets",
        action="store_true",
        help="with --all-sheets, hidden and very hidden sheets too",
    )
    view.add_argument(
        "--notices",
        choices=("summary", "full", "none"),
        default="summary",
        help="what to say on standard error about content not shown: one line per kind "
        "(summary, the default), with the cells (full), or nothing (none)",
    )
    view.add_argument(
        "--strict", action="store_true", help="exit with status 3 when anything is not shown"
    )
    view.add_argument(
        "--suppress",
        action="append",
        default=[],
        metavar="CODE",
        help="do not report CODE or the codes under it, such as 'font' (repeatable)",
    )
    _add_limits(view, ReadLimits())
    _add_recalc(view)
    _add_platform(view)
    _add_region(view, "this computer's own settings")
    _add_notes(view)
    serve = commands.add_parser(
        "serve",
        help="serve a folder of workbooks as HTML",
        description="Serve the .xlsx and .xlsb files under a folder as HTML pages, read-only. "
        "Binds to 127.0.0.1 unless --host says otherwise, and reads only such files inside the "
        "folder. "
        "There is no authentication: with --host, anyone who can reach the address can read "
        "every workbook in the folder. Not for production: it is built on Python's http.server, "
        "which Python's documentation does not recommend for production. For a production "
        "service, call the Python API from a web framework and pass limits=, since the library's "
        "defaults are not memory-safe for untrusted files.",
    )
    serve.add_argument("folder", help="the folder of workbooks")
    serve.add_argument("--host", default="127.0.0.1", help="address to bind (default: 127.0.0.1)")
    serve.add_argument("-p", "--port", type=int, default=8000, help="port (default: 8000)")
    _add_limits(serve, ReadLimits.UNTRUSTED)
    _add_recalc(serve)
    _add_platform(serve)
    _add_region(serve, "the settings of the computer that serves, not the visitor's")
    _add_notes(serve)
    return parser


def _add_limits(command: argparse.ArgumentParser, defaults: ReadLimits) -> None:
    """The options behind ``ReadLimits``: ``--max-parts`` for ``max_parts``, and so on."""
    helps = {
        "max_parts": "parts (files) in the package",
        "max_part_bytes": "decompressed bytes of any one part",
        "max_total_bytes": "decompressed bytes of all parts",
        "max_cells": "rows times columns of a sheet read or laid out",
        "max_vml_bytes": "decompressed bytes of a legacy (VML) drawing part",
    }
    for field in dataclasses.fields(ReadLimits):
        default = getattr(defaults, field.name)
        command.add_argument(
            "--" + field.name.replace("_", "-"),
            dest=field.name,
            type=_count,
            default=default,
            metavar="N",
            help=f"refuse more than this many {helps[field.name]} (default: {default})",
        )


def _add_recalc(command: argparse.ArgumentParser) -> None:
    command.add_argument(
        "--recalc-on-load",
        choices=(*RECALC_ON_LOAD, *RENAMED),  # the earlier words: deprecated, to be removed in 1.0
        default="excel",
        metavar="{" + ",".join(RECALC_ON_LOAD) + "}",
        help="which formulas show a computed value: those Excel recalculates on opening the "
        "file (excel, the default), every formula (full), or only those without a cached "
        "value and the volatile ones (off)",
    )


def _recalc_word(args: argparse.Namespace, err: TextIO) -> None:
    """``--recalc-on-load`` in the new words: an earlier one is taken, with a line saying so."""
    new = RENAMED.get(args.recalc_on_load)
    if new is not None:
        _say(
            err,
            f"sheetmosaic: --recalc-on-load {args.recalc_on_load} is deprecated and will be "
            f"removed in 1.0: use --recalc-on-load {new}",
        )
        args.recalc_on_load = new


def _add_notes(command: argparse.ArgumentParser) -> None:
    command.add_argument(
        "--notes",
        choices=NOTES_OPTIONS,
        default="off",
        help="which notes and threaded comments to show, as Sheet.layout's notes: none (off, "
        "the default), what Excel draws as the sheet opens (shown), those and the other notes "
        "on hover in HTML (hover), or every note's box (all)",
    )


def _add_platform(command: argparse.ArgumentParser) -> None:
    command.add_argument(
        "--platform",
        choices=("mac", "windows"),
        default=DEFAULT_PLATFORM_NAME,
        help="which Excel to show the workbook as: Excel for Windows at 96 dpi (windows, the "
        "default) or Excel for Mac (mac)",
    )


def _add_region(command: argparse.ArgumentParser, system: str) -> None:
    command.add_argument(
        "--region",
        type=_region,
        metavar="TAG",
        help="the region whose settings Excel has, such as de-DE: its separators, dates, names and "
        f"currency; or {SYSTEM}, {system}, as its Excel takes them. On a Mac, --region {SYSTEM} "
        "alone still shows Excel for Windows' layout: add --platform mac for what that Mac's Excel "
        "shows (default: the United States', whatever this computer's locale)",
    )


def _region(text: str) -> xlformat.RegionalSettings | str:
    if text == SYSTEM:
        return text  # read once the whole command line is known to be right
    try:
        return xlformat.RegionalSettings(text)
    except ValueError as error:
        raise argparse.ArgumentTypeError(str(error)) from None


_PYTHON_ADVICE = re.compile(r"(: (state|name) |\. Name a region ).*", re.DOTALL)
"""The end of ``from_system``'s errors: what to do in Python. The command says it its own way."""


def _no_system_region(error: Exception) -> str:
    """Why this computer's settings cannot be taken, and what to do on the command line."""
    reason = _PYTHON_ADVICE.sub("", str(error)).replace("from_system()", f"--region {SYSTEM}")
    named = "" if f"--region {SYSTEM}" in reason else f"--region {SYSTEM}: "
    return f"{named}{reason}; name a region instead, such as --region de-DE"


def _count(text: str) -> int:
    value = int(text)
    if value < 0:
        raise argparse.ArgumentTypeError(f"not a count: {text}")
    return value


def _limits(args: argparse.Namespace) -> ReadLimits:
    values = {field.name: getattr(args, field.name) for field in dataclasses.fields(ReadLimits)}
    return ReadLimits(**values)


def _serve(args: argparse.Namespace, out: TextIO, err: TextIO) -> int:
    from sheetmosaic._serve import make_server

    _recalc_word(args, err)
    try:
        server = make_server(
            args.folder,
            args.host,
            args.port,
            limits=_limits(args),
            recalc_on_load=args.recalc_on_load,
            platform=args.platform,
            regional_settings=args.region,
            notes=args.notes,
        )
    except (NotADirectoryError, OSError) as error:
        _say(err, f"sheetmosaic: {error}")
        return 1
    host, port = str(server.server_address[0]), server.server_address[1]
    _say(out, f"sheetmosaic: serving {args.folder} at http://{host}:{port}/ (Ctrl-C to stop)")
    out.flush()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0


def _view(args: argparse.Namespace, out: TextIO, err: TextIO) -> int:
    _recalc_word(args, err)
    given = (
        ("--zoom", args.zoom is not None),
        ("--page-breaks", args.page_breaks),
        ("--fonts", args.fonts is not None),
    )
    html_only = [o for o, asked in given if asked]
    if html_only and args.to != "html" and not (args.all_sheets and args.to is None):
        _say(err, f"sheetmosaic: {html_only[0]} draws HTML only (use -t html)")
        return 2
    if args.zoom is not None and not MIN_ZOOM <= args.zoom <= MAX_ZOOM:
        _say(err, f"sheetmosaic: --zoom must be from {MIN_ZOOM} to {MAX_ZOOM}")
        return 2
    if args.all_sheets:
        refused = _all_sheets_refused(args)
        if refused:
            _say(err, f"sheetmosaic: --all-sheets {refused}")
            return 2
    elif args.print_area and args.ref is not None:
        _say(err, "sheetmosaic: --print-area shows the print area; it takes no --ref")
        return 2
    elif args.hidden_sheets:
        _say(err, "sheetmosaic: --hidden-sheets goes with --all-sheets (-s names a hidden sheet)")
        return 2
    try:
        with open_book(
            args.file,
            limits=_limits(args),
            recalc_on_load=args.recalc_on_load,
            platform=args.platform,
            regional_settings=args.region,
        ) as book:
            if args.list:
                for info in book.sheets:
                    _say(out, _listed(info))
                return 0
            if args.all_sheets:
                return _all_sheets(args, book, out, err)
            if args.print_area:
                sheets, problem = book._print_area_sheets(args.sheet)
                sheets = sheets or (book.sheet(args.sheet),)
            else:
                sheets, problem = (book.sheet(args.sheet, ref=args.ref),), None
    except FileNotFoundError:
        _say(err, f"sheetmosaic: no such file: {args.file}")
        return 1
    except PackageError as error:
        _say(err, f"sheetmosaic: cannot read {args.file}: {error}")
        return 1
    except (KeyError, ValueError) as error:
        message = error.args[0] if error.args else str(error)
        _say(err, f"sheetmosaic: {message}")
        return 1
    except Exception as error:  # an unreadable file: xlio and zipfile raise many kinds
        _say(err, f"sheetmosaic: cannot read {args.file}: {error}")
        return 1
    backend = _backend(args, out)
    try:
        blocks = [s.layout(backend.mode, show_hidden=args.hidden, notes=args.notes) for s in sheets]
    except PackageError as error:
        _say(err, f"sheetmosaic: cannot show {args.file}: {error}")
        return 1
    return _report(args, list(_write_blocks(backend, blocks, problem, out)), err)


def _report(args: argparse.Namespace, notices: list[Notice], err: TextIO) -> int:
    """Write the notices as ``--notices`` asks; the exit status."""
    found = [n for n in notices if not any(n.matches(c) for c in args.suppress)]
    if args.notices != "none":
        for notice in found:
            _say(err, f"sheetmosaic: {notice.code}: {notice.message}")
            if args.notices == "full" and notice.cells:
                more = " ..." if notice.context.get("truncated") else ""
                _say(err, "  cells: " + " ".join(str(r) for r in notice.cells) + more)
    return 3 if args.strict and any(counts(n) for n in found) else 0


_KIND_LABELS = {
    "chartsheet": "chartsheet, not shown",
    "dialogsheet": "dialog sheet, not shown",
    "macrosheet": "macro sheet",
}
_STATE_LABELS = {"hidden": "hidden", "very_hidden": "very hidden"}


def _listed(info: SheetInfo) -> str:
    """A line of ``--list``: the name, and what the sheet is unless a visible worksheet."""
    notes = [n for n in (_STATE_LABELS.get(info.state), _KIND_LABELS.get(info.kind)) if n]
    return f"{info.name}  ({', '.join(notes)})" if notes else info.name


def _all_sheets_refused(args: argparse.Namespace) -> str:
    """Why ``--all-sheets`` cannot go with the other options given; empty when it can."""
    if args.to not in (None, "html"):
        return f"draws an HTML page; -t {args.to} has no workbook page (use -t html)"
    if args.sheet is not None or args.ref is not None:
        return "draws every sheet whole; it takes no --sheet or --ref"
    if args.print_area:
        return "draws every sheet whole; it takes no --print-area"
    if args.list:
        return "and --list cannot go together"
    return ""


def _all_sheets(args: argparse.Namespace, book: Book, out: TextIO, err: TextIO) -> int:
    found: list[Notice] = []
    page = render_workbook(
        book,
        hidden_sheets=args.hidden_sheets,
        show_hidden=args.hidden,
        notes=args.notes,
        on_notice=found.append,
        column_headings=args.column_headings,
        row_headings=args.row_headings,
        zoom=args.zoom,
        page_breaks=args.page_breaks,
    )
    assert page is not None
    out.write(page)
    return _report(args, found, err)


def _say(stream: TextIO, line: str) -> None:
    """One line for the reader. It can quote a sheet, a part or a file, so it may not be trusted."""
    stream.write(one_line(line) + "\n")


def _backend(args: argparse.Namespace, out: TextIO) -> Backend:
    name = args.to
    if name is None:
        terminal = hasattr(out, "isatty") and out.isatty()
        name = "rich" if terminal and importlib.util.find_spec("rich") else "text"
    if name == "rich":
        return RichBackend(column_headings=args.column_headings, row_headings=args.row_headings)
    if name == "text":
        return TextBackend(column_headings=args.column_headings, row_headings=args.row_headings)
    if name == "html":
        return HTMLBackend(
            column_headings=args.column_headings,
            row_headings=args.row_headings,
            zoom=args.zoom,
            page_breaks=args.page_breaks,
            fonts=args.fonts or "embed",
        )
    return get_backend(name)


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
