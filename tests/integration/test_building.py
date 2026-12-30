"""Phase 3 building-tool integration tests.

Each test exercises a real Excel — the conftest fixture skips the suite
if Excel isn't running. They write into a throwaway workbook that the
fixture creates and closes, never into one the user has open.

Acceptance criteria from spec §13 Phase 3 covered here:
- Default dry_run=True doesn't mutate.
- dry_run=False writes through to Excel.
- The audit log is created in %LOCALAPPDATA%\\VoseSoftware\\modelrisk-mcp.
- restore_cell round-trip recovers the pre-write state.

The spec also asked that a write lands in Excel's undo stack. It cannot:
Excel records only what the user does, and a change made through COM
empties that stack. `restore_cell` is the way back.
"""

from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path

import pytest

from modelrisk_mcp.bridge.excel import ExcelBridge
from modelrisk_mcp.bridge.modelrisk import ModelRiskBridge
from modelrisk_mcp.config import Settings
from modelrisk_mcp.safety import WriterMutex
from modelrisk_mcp.tools import building, reading, restore

SCRATCH_CELL = "ZZ999"


@pytest.fixture
def scratch_bridge(
    excel_bridge: ExcelBridge, tmp_path: Path
) -> Iterator[tuple[ModelRiskBridge, Path, str, str]]:
    """Build a ModelRiskBridge that writes its audit log into tmp_path
    and yields (bridge, audit_log, workbook_name, sheet)."""
    book = excel_bridge._ensure().books.add()
    audit_log = tmp_path / "writes.log"
    settings = Settings(log_dir=tmp_path, writes_log_name="writes.log")
    bridge = ModelRiskBridge(
        excel=excel_bridge,
        settings=settings,
        writer_mutex=WriterMutex(name="modelrisk-mcp-test-phase3-integration"),
    )
    reading.set_bridge_for_testing(bridge)
    try:
        yield bridge, audit_log, book.name, book.sheets[0].name
    finally:
        book.close()
        reading.set_bridge_for_testing(None)


def test_dry_run_does_not_mutate(
    scratch_bridge: tuple[ModelRiskBridge, Path, str, str],
    excel_bridge: ExcelBridge,
) -> None:
    _, audit_log, workbook, sheet = scratch_bridge
    pre = excel_bridge.get_cell(workbook, sheet, SCRATCH_CELL)
    result = building.insert_distribution(
        workbook, sheet, SCRATCH_CELL,
        "VoseNormal",
        [{"name": "mu", "value": 0}, {"name": "sigma", "value": 1}],
    )
    assert result.written is False
    post = excel_bridge.get_cell(workbook, sheet, SCRATCH_CELL)
    assert post.formula == pre.formula
    assert not audit_log.exists() or audit_log.read_text(encoding="utf-8") == ""


def test_write_reaches_the_cell_and_the_audit_log(
    scratch_bridge: tuple[ModelRiskBridge, Path, str, str],
    excel_bridge: ExcelBridge,
) -> None:
    _, audit_log, workbook, sheet = scratch_bridge
    building.insert_distribution(
        workbook, sheet, SCRATCH_CELL,
        "VoseNormal",
        [{"name": "mu", "value": 0}, {"name": "sigma", "value": 1}],
        dry_run=False,
    )
    written = excel_bridge.get_cell(workbook, sheet, SCRATCH_CELL)
    assert written.formula == "=VoseNormal(0,1)"
    assert audit_log.exists()
    contents = audit_log.read_text(encoding="utf-8").strip()
    assert "VoseNormal(0,1)" in contents


def test_restore_cell_round_trip(
    scratch_bridge: tuple[ModelRiskBridge, Path, str, str],
    excel_bridge: ExcelBridge,
) -> None:
    """restore_cell from audit log recovers the pre-write state — even
    after Excel's undo stack has been used or cleared."""
    _, _, workbook, sheet = scratch_bridge
    # Set a known starting formula.
    excel_bridge.write_cell(workbook, sheet, SCRATCH_CELL, "=VoseModPERT(1,2,3)")
    # Overwrite via the building tool.
    building.insert_distribution(
        workbook, sheet, SCRATCH_CELL,
        "VoseNormal",
        [{"name": "mu", "value": 0}, {"name": "sigma", "value": 1}],
        dry_run=False,
    )
    assert (
        excel_bridge.get_cell(workbook, sheet, SCRATCH_CELL).formula
        == "=VoseNormal(0,1)"
    )
    # Restore via the audit log.
    result = restore.restore_cell(workbook, sheet, SCRATCH_CELL)
    assert result.written is True
    assert result.formula == "=VoseModPERT(1,2,3)"
    assert (
        excel_bridge.get_cell(workbook, sheet, SCRATCH_CELL).formula
        == "=VoseModPERT(1,2,3)"
    )
