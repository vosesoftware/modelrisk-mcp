"""Simulation tools (§7.4) — drive a Monte Carlo run from the MCP client.

Implementation strategy:

The ATL's IModelRiskSimulation::StartSimulation and
IModelRiskSimulationResults::SaveResultsToFile are both reachable from
outside Excel via plain `Application.Run` against the XLL command
surface — no in-process ATL Dispatch required. See
`bridge/simulation.py` for the full protocol reference.

A single tool, `run_simulation`, hides the two underlying Application.Run
calls and auto-pins the produced .vmrs so the caller's next
get_simulation_results call finds it.
"""

from __future__ import annotations

from typing import Annotated, Literal

from pydantic import BaseModel, Field

from modelrisk_mcp.errors import ParameterMismatchError
from modelrisk_mcp.schemas.results import ScenarioSweepResult
from modelrisk_mcp.server import mcp
from modelrisk_mcp.tools.reading import get_bridge


class RunSimulationResult(BaseModel):
    """Compact JSON shape returned by the run_simulation tool."""

    workbook_name: str
    vmrs_path: str
    # The number of iterations the sim actually ran. Named `samples`
    # to match what ModelRisk's own UI calls it and what the parameter
    # input uses. Previously this object exposed both `samples` and
    # `iterations` with identical values — confusing and an attractive
    # nuisance for callers passing `iterations` as input (which got
    # silently dropped). The canonical name is now `samples`.
    samples: int
    seed: int
    next_step: str = Field(
        description=(
            "Suggested follow-up call for the MCP client — typically "
            "`get_simulation_results` to pull the per-output statistics."
        )
    )
    note: str | None = Field(
        default=None,
        description=(
            "Set when ModelRisk's own save returned a different run (its "
            "results window had another run loaded) and the .vmrs was "
            "rebuilt from this run's ModelRisk run file, or when Turbo was "
            "asked for and the classic engine ran instead, and why. The "
            "results are this run's either way."
        ),
    )
    engine: Literal["classic", "turbo"] = Field(
        default="classic",
        description=(
            "The engine whose run was saved. 'classic' after a request for "
            "'turbo' means Turbo could not run the workbook; `note` says why."
        ),
    )


@mcp.tool(
    description=(
        "ModelRisk: Run a Monte Carlo simulation on the active (or named) "
        "workbook and save the results to a `.vmrs` file. Defaults to "
        "1000 iterations with a fixed seed for reproducibility, and "
        "saves the .vmrs next to the workbook as `<book>.vmrs`. The "
        "simulation is run via the same XLL commands ModelRisk's own "
        "ribbon uses (VoseStartSimulCustom12 + VoseGetDataSZ12 with the "
        "SaveResultsToFile session), so behaviour matches what you'd "
        "see clicking 'Start' manually. ModelRisk simulates the active "
        "workbook, so a named workbook is made active first. The saved "
        ".vmrs is checked to hold this run (workbook, start time, "
        "iterations) before success is reported. Blocks until the "
        "simulation completes. After this returns, call "
        "get_simulation_results — the produced .vmrs is automatically "
        "pinned as the active results source. engine='turbo' runs "
        "ModelRisk's Turbo engine (its 'Fast Simulation'), often much "
        "faster. Turbo cannot evaluate every function: "
        "the engine's own check runs first, and the classic engine runs "
        "instead (see `note` and `engine` in the result) when Turbo cannot "
        "run the workbook or returns NaN outputs. Turbo can still give "
        "results that differ from the classic engine's for some functions, "
        "so confirm figures that matter with the classic engine. A Turbo "
        "run shows ModelRisk's progress window and opens its results in "
        "ModelRisk's results window."
    )
)
def run_simulation(
    workbook_name: Annotated[
        str | None,
        Field(
            description=(
                "Workbook file name (e.g. 'model.xlsx'). Omit for the "
                "active workbook."
            )
        ),
    ] = None,
    samples: Annotated[
        int | None,
        Field(
            ge=1,
            le=1_000_000,
            description=(
                "Iteration count. Default: 1000. Either `samples` or "
                "`iterations` is accepted (they mean the same thing). "
                "If both are passed, `samples` wins."
            ),
        ),
    ] = None,
    iterations: Annotated[
        int | None,
        Field(
            ge=1,
            le=1_000_000,
            description=(
                "Alias for `samples`. ModelRisk's UI calls this "
                "'samples'; many users call it 'iterations'. Both work."
            ),
        ),
    ] = None,
    seed: Annotated[
        int,
        Field(description="Random seed for reproducibility (fixed seed)."),
    ] = 1,
    save_to: Annotated[
        str | None,
        Field(
            description=(
                "Absolute path to write the .vmrs. Default: next to the "
                "workbook as `<book_stem>.vmrs`. For OneDrive-hosted "
                "workbooks (where path resolution can fail) the default "
                "falls back to the user's Desktop folder."
            )
        ),
    ] = None,
    engine: Annotated[
        Literal["classic", "turbo"],
        Field(
            description=(
                "'classic' (default): ModelRisk's own engine, in Excel. "
                "'turbo': ModelRisk's Turbo engine; .xlsx and .xlsm "
                "workbooks only, and falls back to classic when it cannot "
                "run the workbook."
            )
        ),
    ] = "classic",
) -> RunSimulationResult:
    # Resolve samples / iterations alias. Loud failure if the caller
    # somehow passed both with different values — silent drops are
    # exactly the bug we're fixing here.
    if samples is not None and iterations is not None and samples != iterations:
        raise ParameterMismatchError(
            f"run_simulation received both samples={samples} and "
            f"iterations={iterations}. Pass one or the other, not both "
            "with conflicting values."
        )
    effective_samples = samples if samples is not None else iterations
    if effective_samples is None:
        effective_samples = 1000
    bridge = get_bridge()
    result = bridge.run_simulation(
        workbook=workbook_name,
        samples=effective_samples,
        seed=seed,
        save_to=save_to,
        engine=engine,
    )
    return RunSimulationResult(
        workbook_name=result.workbook_name,
        vmrs_path=result.vmrs_path,
        samples=effective_samples,
        seed=seed,
        next_step=(
            "Call get_simulation_results to read per-output statistics. "
            "The produced .vmrs is already pinned as the active source."
        ),
        note=result.note,
        engine="turbo" if result.engine == "turbo" else "classic",
    )


@mcp.tool(
    description=(
        "ModelRisk: Sweep a single input cell across multiple "
        "deterministic values, running a full simulation at each. "
        "Returns per-output P5 / P50 / P95 / mean for every scenario "
        "value. Useful for what-if analysis: 'what if widget cost is "
        "$50 vs $75 vs $100'. The cell's original formula is captured "
        "before the sweep and restored afterwards (even on error), so "
        "the workbook ends in its pre-call state. Each scenario takes "
        "roughly the same time as one `run_simulation` call, so keep "
        "the values list short — 3-7 scenarios is a normal range."
    )
)
def run_scenarios(
    sheet: Annotated[str, Field(description="Sheet name holding the input cell.")],
    cell: Annotated[
        str, Field(description="A1-style cell reference for the input to sweep.")
    ],
    values: Annotated[
        list[float],
        Field(
            min_length=1,
            max_length=20,
            description="Deterministic values to test (1-20 scenarios).",
        ),
    ],
    samples: Annotated[
        int, Field(ge=1, le=100_000, description="Iterations per scenario.")
    ] = 1000,
    seed: Annotated[
        int, Field(description="Fixed seed (same seed across scenarios).")
    ] = 1,
    workbook_name: Annotated[
        str | None,
        Field(description="Workbook name. Omit for the active workbook."),
    ] = None,
) -> ScenarioSweepResult:
    return get_bridge().run_scenarios(
        sheet,
        cell,
        values,
        workbook=workbook_name,
        samples=samples,
        seed=seed,
    )


__all__ = ["RunSimulationResult", "run_scenarios", "run_simulation"]
