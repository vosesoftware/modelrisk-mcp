"""Integration tests for the §7.1 reading tools.

Runs the tools through their MCP entry points against a real Excel, on
a small model whose contents are known. It is in a throwaway workbook
that each run creates and closes, so the user's open workbooks are
never touched. The conftest fixture skips the suite if Excel isn't
running.
"""

from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path
from typing import Any

import pytest

from modelrisk_mcp.bridge.excel import ExcelBridge
from modelrisk_mcp.bridge.modelrisk import ModelRiskBridge
from modelrisk_mcp.tools import reading


@pytest.fixture(scope="module")
def model(
    excel_bridge: ExcelBridge, tmp_path_factory: pytest.TempPathFactory
) -> Iterator[tuple[str, Path]]:
    """An input X = N(0,1), a price that is a plain number, an output, a
    label, and nothing else. Yields the workbook's name and path."""
    path = tmp_path_factory.mktemp("reading") / "reading_test.xlsx"
    book = excel_bridge._ensure().books.add()
    try:
        sheet = book.sheets[0]
        sheet.name = "Model"
        sheet.range("A1").value = "Price"
        sheet.range("B1").value = 100
        sheet.range("B2").formula = '=VoseInput("X")+VoseNormal(0,1)'
        sheet.range("B3").formula = '=VoseOutput("Y")+B1+B2*2'
        book.save(str(path))
        yield book.name, path
    finally:
        book.close()


@pytest.fixture(autouse=True)
def _install_bridge(excel_bridge: ExcelBridge) -> Iterator[None]:
    bridge = ModelRiskBridge(excel_bridge)
    reading.set_bridge_for_testing(bridge)
    yield
    reading.set_bridge_for_testing(None)


def _only(answer: dict[str, Any], what: str) -> Any:
    assert answer["count"] == len(answer[what]) == 1, answer
    return answer[what][0]


def test_list_open_workbooks_finds_the_model(model: tuple[str, Path]) -> None:
    """§13 Phase 2 acceptance: this is the headline reading tool."""
    answer = reading.list_open_workbooks()
    assert answer["count"] == len(answer["workbooks"])
    found = {w.name: w for w in answer["workbooks"]}[model[0]]
    assert found.sheets == ["Model"] and found.active_sheet == "Model"


def test_get_workbook_summary_counts_the_cells(model: tuple[str, Path]) -> None:
    summary = reading.get_workbook_summary(model[0])
    assert summary.sheets == ["Model"]
    assert (summary.input_count, summary.output_count, summary.distribution_count) == (1, 1, 1)
    assert (summary.formula_cell_count, summary.numeric_cell_count) == (2, 1)


def test_list_modelrisk_inputs_and_outputs(model: tuple[str, Path]) -> None:
    given = _only(reading.list_modelrisk_inputs(model[0]), "inputs")
    assert (given.name, given.ref.cell, given.formula) == ("X", "B2", '=VoseInput("X")+VoseNormal(0,1)')
    out = _only(reading.list_modelrisk_outputs(model[0]), "outputs")
    assert (out.name, out.ref.cell) == ("Y", "B3")


def test_list_distributions(model: tuple[str, Path]) -> None:
    found = _only(reading.list_distributions(model[0]), "distributions")
    assert (found.function_name, found.ref.cell) == ("VoseNormal", "B2")
    assert found.function_name in reading.get_bridge().catalogue


def test_find_hard_coded_inputs(model: tuple[str, Path]) -> None:
    found = _only(reading.find_hard_coded_inputs(model[0]), "candidates")
    assert found == {"workbook": model[0], "sheet": "Model", "cell": "B1"}


def test_get_simulation_results_after_a_run(
    model: tuple[str, Path], modelrisk_bridge: ModelRiskBridge
) -> None:
    reading.set_bridge_for_testing(modelrisk_bridge)
    modelrisk_bridge.run_simulation(workbook=model[0], samples=500, seed=1)
    found = _only(reading.get_simulation_results(model[0]), "results")
    assert (found.output_name, found.iterations) == ("Y", 500)
    assert found.mean == pytest.approx(100, abs=0.5)
