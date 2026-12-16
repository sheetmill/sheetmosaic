import importlib.util
import re
from pathlib import Path
from typing import Any

import pytest

from tests.capture_report import REPORT
from tests.watchdog import watch_session


def _needing_openpyxl() -> list[str]:
    """Test modules that build workbooks with openpyxl, directly or through a module they import.

    openpyxl is a development dependency: the sdist's tests run without it, so these are left
    out there (``pytest_report_header`` says how many).
    """
    here = Path(__file__).parent
    sources = {p.stem: p.read_text(encoding="utf-8") for p in here.glob("*.py")}
    # The capture modules some suites import, which build their workbooks with openpyxl too.
    sources |= {
        f"capture.{p.stem}": p.read_text(encoding="utf-8")
        for p in (here.parent / "capture").glob("*.py")
    }
    uses = {
        name: set(re.findall(r"^\s*from tests\.(\w+) import", text, re.M))
        | {f"capture.{m}" for m in re.findall(r"^\s*from capture\.(\w+) import", text, re.M)}
        | {
            f"capture.{m.strip()}"
            for group in re.findall(r"^\s*from capture import ([\w, ]+)", text, re.M)
            for m in group.split(",")
            for m in [m.split(" as ")[0]]
        }
        for name, text in sources.items()
    }
    needs = {
        name
        for name, text in sources.items()
        if re.search(r"^\s*(import|from) openpyxl", text, re.M)
    }
    while more := {name for name in sources if name not in needs and uses[name] & needs}:
        needs |= more
    return sorted(f"{name}.py" for name in needs if name.startswith("test_"))


collect_ignore = [] if importlib.util.find_spec("openpyxl") else _needing_openpyxl()


def pytest_report_header() -> str | None:
    if collect_ignore:
        return f"openpyxl is not installed: {len(collect_ignore)} test modules that use it left out"
    return None


def pytest_sessionstart(session: pytest.Session) -> None:
    """A guard that regresses must cost a failed run, not the machine's memory."""
    watch_session()


def pytest_sessionfinish(session: pytest.Session) -> None:
    """Under pytest-xdist, hand this worker's capture lines to the controller, which prints them."""
    workeroutput = getattr(session.config, "workeroutput", None)
    if workeroutput is not None:
        workeroutput["captures"] = dict(REPORT)


@pytest.hookimpl(optionalhook=True)
def pytest_testnodedown(node: Any, error: object) -> None:
    """Collect a pytest-xdist worker's capture lines (``pytest_sessionfinish``)."""
    REPORT.update(getattr(node, "workeroutput", {}).get("captures", {}))


def pytest_terminal_summary(terminalreporter: pytest.TerminalReporter) -> None:
    """Report the rows compared with Excel and the known deviations, on every run.

    The lines come in the order of their keys, so a run spread over workers prints them as a
    serial run does.
    """
    if REPORT:
        terminalreporter.section("captures")
        for _, line in sorted(REPORT.items()):
            terminalreporter.write_line(line)
