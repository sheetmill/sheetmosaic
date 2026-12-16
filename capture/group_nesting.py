"""Capture how Excel places the members of nested groups, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.group_nesting run
    uv run --group capture python -m capture.group_nesting read      # the saved captures again
    uv run --group capture python -m capture.group_nesting build PATH  # the workbook only

Built and measured as ``drawing_layers`` builds and measures its cases (each object in a color of
its own, its box and area in its region), one window: groups three deep; a turned group in a
turned group; flips inside a turned group, at each level; groups turned 90 degrees twice;
groups scaled unevenly inside groups scaled the other way; a member turned in a group scaled
unevenly; an inner group whose child space starts away from zero; a picture in a turned inner
group. Each member is set off its group's center, so that a turn or a flip moves it. ``read``
writes ``tests/captures/group_nesting.tsv``.
"""

from __future__ import annotations

import sys
from pathlib import Path

import openpyxl

from capture import cli
from capture.drawing import Group
from capture.drawing_layers import COLUMNS, Case, _f, _g, _p, _s, _two
from capture.drawing_layers import measure as measure_layers
from capture.drawing_layers import measured as measured_layers
from capture.drawing_layers import postprocess as postprocess_layers

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "group_nesting"
OUTPUT = ROOT / "tests" / "captures" / "group_nesting.tsv"
ZOOMS = (100,)
MARKERS = ("A1", "AN40")
WINDOW = "all"
SPACE = (0, 0, 1_000_000, 1_000_000)


def _inner(name: str, frame: tuple[int, int, int, int], members: tuple, **kwargs: object) -> Group:
    """A group inside a group, at ``frame`` of its parent's child space."""
    return Group(name=name, frame=frame, child=kwargs.pop("child", SPACE), members=members,
                 **kwargs)  # type: ignore[arg-type]  # fmt: skip


def _column(column: str, step: int) -> str:
    """The column ``step`` right of ``column`` (one letter), up to AZ."""
    k = ord(column) - ord("A") + step
    return chr(ord("A") + k) if k < 26 else "A" + chr(ord("A") + k - 26)


def _cases() -> tuple[Case, ...]:
    found = []

    def case(column: str, row: int, name: str, group: Group) -> None:
        region = (f"{column}{row}", f"{_column(column, 6)}{row + 8}")
        found.append(Case("nesting", name, region, (group,)))

    def anchor(column: str, row: int) -> dict[str, object]:
        return _two(f"{_column(column, 2)}{row + 2}", f"{_column(column, 5)}{row + 7}")

    name = "three deep"
    case("B", 2, name, _g(name, anchor("B", 2), (
        _s(f"{name}: outer member", frame=_f(0, 0, 0.3, 0.3)),
        _inner(f"{name}: middle", _f(0.3, 0.2, 0.7, 0.8), (
            _s(f"{name}: middle member", frame=_f(0, 0.6, 0.3, 0.4)),
            _inner(f"{name}: inner", _f(0.4, 0, 0.6, 0.6), (
                _s(f"{name}: inner member", frame=_f(0.5, 0.5, 0.5, 0.5)),
            )),
        )),
    )))  # fmt: skip
    name = "turned in turned"
    case("J", 2, name, _g(name, anchor("J", 2), (
        _inner(f"{name}: inner", _f(0.1, 0.1, 0.8, 0.6), (
            _s(f"{name}: member", frame=_f(0.6, 0, 0.4, 0.5)),
        ), rotation=45),
    ), rotation=30))  # fmt: skip
    name = "flips in a turn"
    case("R", 2, name, _g(name, anchor("R", 2), (
        _s(f"{name}: outer member", frame=_f(0, 0, 0.25, 0.4)),
        _inner(f"{name}: inner", _f(0.3, 0.3, 0.7, 0.7), (
            _s(f"{name}: inner member", frame=_f(0.6, 0, 0.4, 0.4), rotation=20),
        ), flip_h=True),
    ), rotation=30, flip_v=True))  # fmt: skip
    name = "turned 90 twice"
    case("Z", 2, name, _g(name, anchor("Z", 2), (
        _inner(f"{name}: inner", _f(0, 0, 1, 0.5), (
            _s(f"{name}: member", frame=_f(0.7, 0, 0.3, 1)),
        ), rotation=90),
        _s(f"{name}: outer member", frame=_f(0, 0.7, 0.2, 0.3)),
    ), rotation=90))  # fmt: skip
    name = "scaled both ways"
    case("B", 12, name, _g(name, anchor("B", 12), (
        _inner(f"{name}: inner", _f(0, 0, 0.5, 1), (
            _s(f"{name}: member", frame=_f(0, 0, 0.5, 0.25)),
        ), child=(0, 0, 1_000_000, 2_000_000)),
    ), child=(0, 0, 2_000_000, 1_000_000)))  # fmt: skip
    name = "turned in a stretch"
    case("J", 12, name, _g(name, anchor("J", 12), (
        _s(f"{name}: member", frame=_f(0.6, 0.1, 0.3, 0.3), rotation=30),
    ), child=(0, 0, 1_000_000, 2_500_000)))  # fmt: skip
    name = "child space off zero"
    case("R", 12, name, _g(name, anchor("R", 12), (
        _inner(f"{name}: inner", _f(0.2, 0.2, 0.6, 0.6), (
            _s(f"{name}: member", frame=(1_600_000, 1_000_000, 400_000, 1_000_000)),
        ), child=(1_000_000, 1_000_000, 1_000_000, 1_000_000)),
    )))  # fmt: skip
    name = "picture in a turned group"
    case("Z", 12, name, _g(name, anchor("Z", 12), (
        _s(f"{name}: shape", frame=_f(0, 0, 0.4, 0.4)),
        _inner(f"{name}: inner", _f(0.3, 0.3, 0.7, 0.7), (
            _p(f"{name}: picture", frame=_f(0.5, 0, 0.5, 0.6)),
        ), rotation=60, flip_v=True),
    )))  # fmt: skip
    name = "flipped both, member turned"
    case("B", 22, name, _g(name, anchor("B", 22), (
        _s(f"{name}: member", frame=_f(0.6, 0.1, 0.3, 0.5), rotation=30),
        _s(f"{name}: corner", frame=_f(0, 0, 0.2, 0.2)),
    ), flip_h=True, flip_v=True))  # fmt: skip
    name = "turned 150 three deep"
    case("J", 22, name, _g(name, anchor("J", 22), (
        _inner(f"{name}: middle", _f(0, 0, 1, 1), (
            _inner(f"{name}: inner", _f(0.5, 0, 0.5, 0.5), (
                _s(f"{name}: member", frame=_f(0, 0, 0.5, 1)),
            ), rotation=200, flip_h=True),
        ), rotation=-30 % 360),
    ), rotation=150))  # fmt: skip
    return tuple(found)


CASES = _cases()


def fill(ws: object) -> list[str]:
    """The regions' corners."""
    return measured_layers(CASES)


def postprocess(path: Path) -> None:
    postprocess_layers(WINDOW, CASES)(path)


def measure(cap: object) -> list[dict[str, str]]:
    return measure_layers(cap, WINDOW, CASES)


def build(folder: Path) -> list[Path]:
    """The workbook ``group_nesting.xlsx`` in ``folder``."""
    wb = openpyxl.Workbook()
    wb.active.title = "Layers"
    fill(wb.active)
    path = folder / "group_nesting.xlsx"
    wb.save(path)
    postprocess(path)
    return [path]


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(fill, cells=measured_layers(CASES), out=BUILD_DIR, markers=MARKERS, zooms=ZOOMS,
            name="group_nesting", postprocess=postprocess)  # fmt: skip
    write()


def write() -> None:
    """Measure the saved capture again (no Excel) and write ``group_nesting.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [r for cap in load(BUILD_DIR) for r in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: group_nesting\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        paths = build(args.folder)
        print(f"{len(paths)} workbooks in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
