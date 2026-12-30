"""scripts/real_excel_tests.py: what counts as a pass, and when its record is out of date.
The run itself needs Excel and is not tested here."""

from __future__ import annotations

import importlib.util
import json
from pathlib import Path
from typing import Any

import pytest

SCRIPT = Path(__file__).resolve().parents[2] / "scripts" / "real_excel_tests.py"


@pytest.fixture(scope="module")
def script() -> Any:
    spec = importlib.util.spec_from_file_location("real_excel_tests", SCRIPT)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture
def repo(tmp_path: Path) -> Path:
    for name in (
        "pyproject.toml", "uv.lock", "scripts/real_excel_tests.py",
        "src/modelrisk_mcp/server.py", "src/modelrisk_mcp/data/functions.json",
        "tests/integration/test_reading.py",
    ):
        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"one\ntwo\n")
    return tmp_path


def _record(script: Any, repo: Path) -> None:
    (repo / script.RECORD).write_text(
        json.dumps({"date": "2026-12-24", "code": script.fingerprint(repo)}), encoding="utf-8"
    )


def test_no_record_or_a_broken_one_stops_a_release(script: Any, repo: Path) -> None:
    assert "no valid" in script.problem_with_record(repo)
    for content in ("", "[]", "{}"):
        (repo / script.RECORD).write_text(content, encoding="utf-8")
        assert "no valid" in script.problem_with_record(repo)


def test_the_record_holds_for_the_tested_code_only(script: Any, repo: Path) -> None:
    _record(script, repo)
    assert script.problem_with_record(repo) is None
    for name in ("uv.lock", "src/modelrisk_mcp/data/functions.json", "tests/integration/test_reading.py"):
        path = repo / name
        before = path.read_bytes()
        path.write_bytes(before + b"three\n")
        assert "changed since the run of 2026-12-24" in script.problem_with_record(repo), name
        path.write_bytes(before)
    added = repo / "src/modelrisk_mcp/new.py"
    added.write_bytes(b"")
    assert script.problem_with_record(repo) is not None
    added.unlink()
    assert script.problem_with_record(repo) is None


def test_line_endings_and_compiled_files_do_not_count(script: Any, repo: Path) -> None:
    _record(script, repo)
    (repo / "src/modelrisk_mcp/server.py").write_bytes(b"one\r\ntwo\r\n")
    cache = repo / "src/modelrisk_mcp/__pycache__"
    cache.mkdir()
    (cache / "server.pyc").write_bytes(b"x")
    assert script.problem_with_record(repo) is None


def test_a_skipped_test_is_not_a_passed_one(script: Any, tmp_path: Path) -> None:
    report = tmp_path / "report.xml"
    report.write_text(
        '<testsuites><testsuite>'
        '<testcase classname="tests.integration.test_a" name="good"/>'
        '<testcase classname="tests.integration.test_a" name="bad"><failure message="1 != 2"/></testcase>'
        '<testcase classname="tests.integration.test_a" name="broken"><error message="no Excel"/></testcase>'
        '<testcase classname="tests.integration.test_a" name="left"><skipped message="not loaded"/></testcase>'
        '</testsuite></testsuites>',
        encoding="utf-8",
    )
    assert script.outcomes(report) == {
        "passed": ["test_a.good"],
        "failed": ["test_a.bad: 1 != 2", "test_a.broken: no Excel"],
        "skipped": ["test_a.left: not loaded"],
    }
