"""Run the tests that need real Excel and ModelRisk, and keep a record of the run.

GitHub's machines have neither, so there these tests skip. They run on a PC before
each release instead:

    python scripts/real_excel_tests.py --wizards-example <recorded case .json>

It starts its own Excel the way the server does, runs tests/integration, closes that
Excel, and writes tests/integration/real-excel-run.json. A skipped test counts as a
failure: it means that something was not tested. Excel must be closed at the start,
because some of these tests write into the first open workbook.

    python scripts/real_excel_tests.py --check

says whether the record is of the code as it is now. release.yml runs this first, and
a release stops there when it is not. It needs no packages and no Windows.
"""

from __future__ import annotations

import argparse
import csv
import gc
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
TESTS = "tests/integration"
RECORD = f"{TESTS}/real-excel-run.json"
# They need no Excel, so they run beside the others.
HELPER_TESTS = f"{TESTS}/test_wizards_real_helper.py"
# They start an Excel of their own: with the Wizards of the release, not the installed one.
WIZARD_TESTS = f"{TESTS}/test_wizards_in_excel.py"
HELPER_VARIABLE = "MODELRISK_WIZARDS_ASSISTANT"
EXAMPLE_VARIABLE = "MODELRISK_WIZARDS_EXAMPLE"
TESTS_TIMEOUT = 900.0
# ModelRisk's ribbon in Excel. ModelRisk's launcher changes this value when its Excel closes.
RIBBON = r"Software\Microsoft\Office\Excel\Addins\MRConv.Connect"


class CannotRunError(Exception):
    """The run cannot start or go on, with the reason."""


# ----------------------------------------------------------------------
# The record
# ----------------------------------------------------------------------


def fingerprint(root: Path) -> str:
    """One hash over the code, its pinned packages, these tests and this script. The same on
    every machine: Git may have changed the line endings."""
    files = [root / "pyproject.toml", root / "uv.lock", root / "scripts" / Path(__file__).name]
    for folder in ("src/modelrisk_mcp", TESTS):
        files += [
            p for p in (root / folder).rglob("*")
            if p.is_file() and "__pycache__" not in p.parts and p != root / RECORD
        ]
    whole = hashlib.sha256()
    for name, path in sorted((p.relative_to(root).as_posix(), p) for p in files):
        content = hashlib.sha256(path.read_bytes().replace(b"\r\n", b"\n")).hexdigest()
        whole.update(f"{name} {content}\n".encode())
    return whole.hexdigest()


def problem_with_record(root: Path) -> str | None:
    """Why this code may not be released yet, or None."""
    try:
        record = json.loads((root / RECORD).read_text(encoding="utf-8"))
        tested = record["code"]
    except (OSError, ValueError, KeyError, TypeError):
        return f"There is no valid {RECORD}."
    if tested != fingerprint(root):
        return f"The code has changed since the run of {record.get('date')} in {RECORD}."
    return None


# ----------------------------------------------------------------------
# The run
# ----------------------------------------------------------------------


def outcomes(report: Path) -> dict[str, list[str]]:
    """The tests in a JUnit report under "passed", "failed" and "skipped", with the reasons."""
    found: dict[str, list[str]] = {"passed": [], "failed": [], "skipped": []}
    for case in ET.parse(report).getroot().iter("testcase"):
        name = f"{case.get('classname', '').removeprefix('tests.integration.')}.{case.get('name')}"
        bad = next((e for e in case if e.tag in ("failure", "error")), None)
        skipped = case.find("skipped")
        if bad is not None:
            found["failed"].append(f"{name}: {(bad.get('message') or '').strip()[:300]}")
        elif skipped is not None:
            found["skipped"].append(f"{name}: {(skipped.get('message') or '').strip()[:300]}")
        else:
            found["passed"].append(name)
    return found


def excel_ids() -> set[int]:
    listed = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
        capture_output=True, text=True, errors="replace", check=True,
    ).stdout
    return {int(r[1]) for r in csv.reader(listed.splitlines()) if len(r) > 1 and r[0].upper() == "EXCEL.EXE"}


def _file_version(path: Path) -> str:
    import win32api

    info = win32api.GetFileVersionInfo(str(path), "\\")
    high, low = info["FileVersionMS"], info["FileVersionLS"]
    return f"{high >> 16}.{high & 0xFFFF}.{low >> 16}.{low & 0xFFFF}"


def _ribbon_setting(put_back: int | None = None) -> int | None:
    """How Excel loads ModelRisk's ribbon; with `put_back`, set to that again."""
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RIBBON, 0, winreg.KEY_READ | winreg.KEY_WRITE) as key:
            if put_back is not None:
                winreg.SetValueEx(key, "LoadBehavior", 0, winreg.REG_DWORD, put_back)
            return int(winreg.QueryValueEx(key, "LoadBehavior")[0])
    except OSError:
        return None


def _start_excel() -> tuple[Any, int, str]:
    """Excel with ModelRisk, started by the server's own code: a start that leaves ModelRisk's
    functions unknown is one of the faults this run is for."""
    from modelrisk_mcp.bridge.excel import ExcelBridge
    from modelrisk_mcp.bridge.modelrisk import ModelRiskBridge

    bridge = ExcelBridge(auto_launch=True)
    try:
        bridge.connect()
        app = bridge._app
        assert app is not None
        pid = int(app.pid)
    except Exception as exc:
        raise CannotRunError(f"The server could not start Excel with ModelRisk: {exc}") from exc
    give_up = time.monotonic() + 60
    while not ModelRiskBridge(bridge).probe_addin_functional():
        if time.monotonic() >= give_up:
            _close_excel(app, pid)
            raise CannotRunError("The server started Excel, but ModelRisk's functions do not work in it.")
        time.sleep(1)
    return app, pid, f"{app.api.Version}.{app.api.Build}"


def _close_excel(app: Any, pid: int) -> None:
    """Closes the Excel this run started, and no other."""
    try:
        app.api.DisplayAlerts = False
        for book in list(app.books):
            book.close()
        app.api.Quit()
    except Exception as exc:
        print(f"Excel {pid} did not close by itself: {exc}")
    del app
    gc.collect()
    give_up = time.monotonic() + 20
    while pid in excel_ids():
        if time.monotonic() >= give_up:
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True, check=False)
            return
        time.sleep(0.5)


def _start_tests(report: Path, helper: Path, example: Path, *arguments: str) -> subprocess.Popen[bytes]:
    environment = {k: v for k, v in os.environ.items() if not k.startswith("MODELRISK_MCP_")}
    environment |= {
        "PYTHONPATH": str(ROOT / "src"),
        "MODELRISK_AUTO_LAUNCH": "0",  # an Excel that dies fails the tests, and is not replaced
        HELPER_VARIABLE: str(helper),
        EXAMPLE_VARIABLE: str(example),
    }
    return subprocess.Popen(
        # faulthandler prints a trace for each call to an Excel that has gone, also for handled ones
        [
            sys.executable, "-m", "pytest", "-q", "-p", "no:cacheprovider", "-p", "no:faulthandler",
            f"--junitxml={report}", *arguments,
        ],
        cwd=ROOT, env=environment,
    )


def _finish(process: subprocess.Popen[bytes], report: Path) -> dict[str, list[str]]:
    try:
        code = process.wait(TESTS_TIMEOUT)
    except subprocess.TimeoutExpired:
        process.kill()
        raise CannotRunError(f"The tests did not end within {TESTS_TIMEOUT:.0f} seconds.") from None
    if not report.is_file():
        raise CannotRunError(f"pytest ended with code {code} and no report.")
    found = outcomes(report)
    if code != 0 and not found["failed"]:
        found["failed"].append(f"pytest ended with code {code}")
    return found


def run(helper: Path | None, example: Path | None) -> int:
    if sys.platform != "win32":
        raise CannotRunError("These tests need Windows with Excel and ModelRisk.")
    sys.path.insert(0, str(ROOT / "src"))
    import modelrisk_mcp
    from modelrisk_mcp import wizards_helper
    from modelrisk_mcp.bridge.excel import _modelrisk_launcher

    if ROOT not in Path(modelrisk_mcp.__file__).resolve().parents:
        raise CannotRunError(f"Python loads another copy of the code: {modelrisk_mcp.__file__}")
    launcher = _modelrisk_launcher()
    if launcher is None:
        raise CannotRunError("ModelRisk is not installed on this PC.")
    helper = helper or wizards_helper.find_helper()
    if helper is None or not (helper.parent / "Wizards.xll").is_file():
        raise CannotRunError(
            f"ModelRisk Wizards with the AI assistant was not found. Install it, or give --wizards the "
            f"folder with Wizards.xll and {wizards_helper.HELPER_FILE}."
        )
    if example is None or not example.is_file():
        raise CannotRunError("Give --wizards-example the file with the recorded case.")
    if excel_ids():
        raise CannotRunError("Excel is open. Save your work, close Excel, and start this again.")

    os.environ[HELPER_VARIABLE] = str(helper)
    said = wizards_helper.texts()
    if said is None:
        raise CannotRunError(f"{helper} does not answer.")

    code = fingerprint(ROOT)
    ribbon = _ribbon_setting()
    found: list[dict[str, list[str]]] = []
    with tempfile.TemporaryDirectory(prefix="real-excel-") as scratch:
        reports = [Path(scratch) / f"{n}.xml" for n in range(3)]
        app, pid, excel = _start_excel()
        running: list[subprocess.Popen[bytes]] = []
        try:
            print(f"Started Excel {excel} with ModelRisk, process {pid}.")
            running.append(_start_tests(
                reports[0], helper, example, TESTS, f"--ignore={HELPER_TESTS}", f"--ignore={WIZARD_TESTS}"
            ))
            running.append(_start_tests(reports[1], helper, example, HELPER_TESTS))
            found += [_finish(p, r) for p, r in zip(running, reports, strict=False)]
        finally:
            for process in running:
                if process.poll() is None:
                    process.kill()
            _close_excel(app, pid)
        found.append(_finish(_start_tests(reports[2], helper, example, WIZARD_TESTS), reports[2]))

    if ribbon is not None and _ribbon_setting() != ribbon:
        _ribbon_setting(put_back=ribbon)
    left = excel_ids()
    totals = {kind: [line for part in found for line in part[kind]] for kind in found[0]}
    for kind in ("failed", "skipped"):
        for line in totals[kind]:
            print(f"{kind.upper()} {line}")
    print(", ".join(f"{len(lines)} {kind}" for kind, lines in totals.items()))
    if totals["failed"] or totals["skipped"] or not all(part["passed"] for part in found):
        print("Not ready for a release. The record is unchanged.")
        return 1
    if left:
        print(f"The tests passed, but an Excel is still running: {sorted(left)}. The record is unchanged.")
        return 1
    if fingerprint(ROOT) != code:
        print("The code changed during the run. The record is unchanged.")
        return 1
    record = {
        "date": date.today().isoformat(),
        "version": modelrisk_mcp.__version__,
        "passed": len(totals["passed"]),
        "excel": excel,
        "modelrisk": _file_version(launcher),
        "wizards": said["wizardsVersion"],
        "code": code,
    }
    (ROOT / RECORD).write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8", newline="\n")
    print(f"Ready for a release. Commit {RECORD} with it.")
    return 0


def main(arguments: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=re.split(r"\n\n", __doc__ or "")[0])
    parser.add_argument("--check", action="store_true", help="only say whether the record is of this code")
    parser.add_argument("--wizards", type=Path, help="folder with Wizards.xll and its helper; default: the installed one")
    parser.add_argument(
        "--wizards-example", type=Path, default=os.environ.get(EXAMPLE_VARIABLE) or None,
        help=f"the recorded case; default: {EXAMPLE_VARIABLE}",
    )
    given = parser.parse_args(arguments)
    if given.check:
        problem = problem_with_record(ROOT)
        print(problem + " Run scripts/real_excel_tests.py on a PC with Excel and ModelRisk." if problem
              else "The real-Excel tests passed on this code.")
        return 1 if problem else 0
    try:
        example = Path(given.wizards_example).resolve() if given.wizards_example else None
        return run(given.wizards.resolve() / "Wizards.Assistant.exe" if given.wizards else None, example)
    except CannotRunError as stop:
        print(f"{stop} The record is unchanged.")
        return 2


if __name__ == "__main__":
    sys.exit(main())
