"""The design document's references resolve: section numbers and names in the package."""

import ast
import re
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
PACKAGE = ROOT / "src" / "sheetmosaic"
ARCHITECTURE = (ROOT / "ARCHITECTURE.md").read_text(encoding="utf-8")
# Two levels at most in ARCHITECTURE.md; a reference with three or more parts, such as
# ECMA-376's §18.8.19, cites a standard.
SECTION = re.compile(r"§(\d+(?:\.\d+)?[a-z]?)(?![\d.]*\d)")


def tracked() -> list[Path]:
    """The repository's text files: the tracked ones, or under an sdist the files it holds."""
    try:
        listed = subprocess.run(
            ["git", "ls-files"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.split()
        files = [ROOT / name for name in listed]
    except (OSError, subprocess.CalledProcessError):
        files = [p for p in ROOT.rglob("*") if ".venv" not in p.parts and "_build" not in p.parts]
    suffixes = {".md", ".py", ".applescript", ".yml", ".yaml", ".toml", ".html"}
    return sorted(p for p in files if p.suffix in suffixes and p.is_file())


def headings() -> set[str]:
    found = set()
    for line in ARCHITECTURE.splitlines():
        if match := re.match(r"#{2,3} (\d+(?:\.\d+)?[a-z]?)\.? ", line):
            found.add(match[1])
    return found


def test_section_references_resolve():
    known = headings()
    assert {"3.6", "4.7", "7.3", "9", "11"} <= known
    dangling = [
        f"{path.relative_to(ROOT)}:{number}: §{ref}"
        for path in tracked()
        for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1)
        for ref in SECTION.findall(line)
        if ref not in known
    ]
    assert dangling == []


def names(module: Path) -> set[str]:
    """Top-level names of a module, and ``Class.member`` for each class member."""
    tree = ast.parse(module.read_text(encoding="utf-8"))
    found = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.ClassDef)):
            found.add(node.name)
        if isinstance(node, ast.ClassDef):
            found |= {
                f"{node.name}.{item.name}"
                for item in node.body
                if isinstance(item, (ast.FunctionDef, ast.AsyncFunctionDef))
            }
        if isinstance(node, (ast.Assign, ast.AnnAssign)):
            targets = node.targets if isinstance(node, ast.Assign) else [node.target]
            found |= {t.id for t in targets if isinstance(t, ast.Name)}
    return found


@pytest.mark.parametrize(
    "reference", sorted(set(re.findall(r"`(_[a-z_]+)\.(\w+(?:\.\w+)?)`", ARCHITECTURE)))
)
def test_module_references_resolve(reference):
    module, name = reference
    if name == "py":
        assert (PACKAGE / f"{module}.py").is_file(), f"{module}.py"
    else:
        assert name in names(PACKAGE / f"{module}.py"), f"{module}.{name}"


def test_every_capture_is_listed():
    # Each file in tests/captures/ is a row of CAPTURING.md's Suites table and named in §4.9.
    capturing = (ROOT / "CAPTURING.md").read_text(encoding="utf-8")
    start = ARCHITECTURE.index("### 4.9 Captures")
    section = ARCHITECTURE[start : ARCHITECTURE.index("\n### ", start + 1)]
    for path in sorted((ROOT / "tests" / "captures").iterdir()):
        if path.is_dir():
            continue
        suite = path.name.split(".")[0]
        assert f"| `{suite}` |" in capturing, suite
        assert f"`{suite}`" in section, suite
    # Each capture from Excel for Windows and its job are rows of the Windows table.
    for path in sorted((ROOT / "tests" / "captures" / "windows").glob("*")):
        assert f"`windows/{path.name.split('.')[0]}`" in capturing, path.name


RETIRED = (
    "6 pt a level",
    "row-height table",
    "loaded_theme",
    "for now",
    "not yet rows",
    "measures the mac only so far",
    "until the platform setting",
    "as excel for mac lays",
    "captured from excel for mac by",
    "captured from excel 16 for mac, never",
    "excel 2013",
    "excel_2013",
    "`str` enum",
    "str enum",
)
"""Phrases for rules that have changed: an indent is three spaces of the Normal font, rows come from
xlformat's row model, the theme is read through xlio, and Excel for Windows is a platform
sheetmosaic shows, not future work; an error value is a pair, not a ``str`` enum. The changelog
keeps its history."""


def test_no_retired_phrase():
    # Whitespace is joined, so a phrase broken across lines is found too.
    left = {ROOT / "CHANGELOG.md", Path(__file__)}
    found = [
        f"{path.relative_to(ROOT)}: {phrase}"
        for path in tracked()
        if path not in left
        for text in [" ".join(path.read_text(encoding="utf-8").lower().split())]
        for phrase in RETIRED
        if phrase in text
    ]
    assert found == []


def test_no_retired_phrase_in_a_test_name():
    # A test's name is words joined by underscores, read here as words: an underscore is a space.
    import ast

    found = [
        f"{path.relative_to(ROOT)}: {node.name}"
        for path in tracked()
        if path.suffix == ".py" and path.parts[-2] == "tests" and path != Path(__file__)
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8")))
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef))
        for name in [node.name.lower().replace("_", " ")]
        for phrase in RETIRED
        if phrase.replace("_", " ") in name
    ]
    assert found == []


def test_a_release_requires_each_package_once():
    # One "Requires <package>" entry per package in a release's section of the changelog: two
    # would state two minimums for one release.
    import collections

    text = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    for section in re.split(r"^## ", text, flags=re.MULTILINE)[1:]:
        title = section.splitlines()[0]
        found = collections.Counter(re.findall(r"^- Requires (\w+)", section, flags=re.MULTILINE))
        assert [name for name, n in found.items() if n > 1] == [], title


def test_the_notices_page_lists_every_code():
    """``docs/notices.md`` lists every registered code, in order, under its source's heading."""
    from sheetmosaic._notices import FEATURES

    page = ROOT / "docs" / "notices.md"
    if not page.is_file():
        pytest.skip("no docs/ here")
    headings = {
        "## What each output shows or not": "census",
        "## What the file uses that sheetmosaic does not read or show": "reader",
        "## What the layout approximates": "layout",
    }
    listed = []
    source = None
    for line in page.read_text(encoding="utf-8").splitlines():
        source = headings.get(line, source)
        if match := re.fullmatch(r"\| `([a-z_.]+)` \| (.+) \| (\w+) \|", line):
            listed.append((match[1], match[2], match[3], source))
    expected = [(f.code, f.name, f.level, f.source) for f in FEATURES.values()]
    assert listed == expected


FORMER = "sheet" + "peek"
"""The package's name up to 0.9.1, a retired name, spelled so that this file does not hold it."""
FORMER_NOTE = (
    f"The package was published as `{FORMER}` up to 0.9.1; the archived repository "
    f"[sheetmill/{FORMER}](https://github.com/sheetmill/{FORMER}) keeps the Release pages of "
    "0.1.0 to 0.9.1."
)
"""The one line, in README.md and the documentation's landing page, that names it."""
FORMER_PREFIX = re.compile(r"(?<![A-Za-z0-9_])sp-")
"""The prefix of the HTML output's classes and ids up to 0.9.0 (now ``sm-``). The output itself is
checked in ``tests/test_html.py``, since classes and ids are assembled at run time."""


def former_name_lines(path: Path, text: str) -> list[int]:
    """Lines of ``text`` that name the former name, or use the former prefix, outside what keeps it.

    Kept: the captures and their job manifests (``tests/captures/``, data Excel and the capture
    runs wrote); the changelog's released entries (history), among them 0.10.0's entry for the
    rename; the note in README.md and ``docs/index.md``, and in an sdist's
    ``PKG-INFO``, which carries README.md.
    """
    relative = path.relative_to(ROOT).as_posix()
    if relative.startswith("tests/captures/"):
        return []
    lines = text.splitlines()
    kept: set[int] = set()
    if relative == "CHANGELOG.md":
        released = next(i for i, line in enumerate(lines) if line.startswith("## [0."))
        kept |= {i for i in range(released, len(lines)) if not lines[i].startswith("[")}
    if relative in ("README.md", "docs/index.md", "PKG-INFO"):
        kept |= {i for i, line in enumerate(lines) if line == FORMER_NOTE}
    return [
        i + 1
        for i, line in enumerate(lines)
        if (FORMER in line.lower() or FORMER_PREFIX.search(line)) and i not in kept
    ]


def text_files() -> list[Path]:
    """Every text file: the tracked ones, or under an sdist the files it holds."""
    try:
        listed = subprocess.run(
            ["git", "ls-files"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.split()
        files = [ROOT / name for name in listed]
    except (OSError, subprocess.CalledProcessError):
        skip = {".venv", "__pycache__", "_build", "build", "dist"}
        files = [
            p
            for p in ROOT.rglob("*")
            if not skip & set(p.relative_to(ROOT).parts)
            and not any(part.startswith(".") for part in p.relative_to(ROOT).parts)
        ]
    found = []
    for path in sorted(p for p in files if p.is_file() and p != Path(__file__)):
        try:
            path.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            continue
        found.append(path)
    return found


def test_the_former_name_is_only_where_it_is_kept():
    found = [
        f"{path.relative_to(ROOT).as_posix()}:{number}"
        for path in text_files()
        for number in former_name_lines(path, path.read_text(encoding="utf-8"))
    ]
    assert found == []


def test_the_former_name_note_is_given_once():
    for name in ("README.md", "docs/index.md"):
        text = (ROOT / name).read_text(encoding="utf-8")
        assert text.splitlines().count(FORMER_NOTE) == 1, name


def test_the_former_name_scan_finds_it_outside_what_keeps_it():
    # Mutation check: the carve-outs keep only what they name.
    readme = ROOT / "README.md"
    assert former_name_lines(readme, f"{FORMER_NOTE}\nimport {FORMER}\n") == [2]
    assert former_name_lines(ROOT / "PKG-INFO", f"Name: x\n{FORMER_NOTE}\n{FORMER}") == [3]
    assert former_name_lines(ROOT / "src" / "x.py", FORMER.upper()) == [1]
    assert former_name_lines(ROOT / "src" / "x.py", 'f"sp-b-{tag}"\nwsp-x\nsm-b') == [1]
    assert former_name_lines(ROOT / "tests" / "captures" / "x.tsv", FORMER) == []
    changelog = "\n".join(
        [
            "## [Unreleased]",
            "### Changed",
            f"- Renamed to `sheetmosaic`: was `{FORMER}`,",
            f"  `{FORMER}` too.",
            f"- `{FORMER} serve` reads.",
            "## [0.9.0] - 2026-11-30",
            f"- `{FORMER}` released.",
            f"[0.9.0]: https://github.com/sheetmill/{FORMER}/compare/v0.8.0...v0.9.0",
        ]
    )
    assert former_name_lines(ROOT / "CHANGELOG.md", changelog) == [3, 4, 5, 8]


def test_every_class_the_html_backend_writes_is_in_its_page():
    """The HTML page calls its class names public interface: each one the backend writes is in
    its table (the generated families ``sm-b-``, ``sm-f-``, ``sm-g-`` and ``sm-t-`` by prefix)."""
    import re

    source = "".join(
        p.read_text(encoding="utf-8")
        for p in (ROOT / "src" / "sheetmosaic" / "backends" / "html").glob("*.py")
    )
    page = (ROOT / "docs" / "html.md").read_text(encoding="utf-8")
    found = set(re.findall(r"\bsm-[a-z][a-z-]*", source))
    missing = sorted(c for c in found if f"`{c}" not in page)
    assert missing == []
