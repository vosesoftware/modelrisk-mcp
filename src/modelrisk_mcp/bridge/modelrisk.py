"""ModelRiskBridge — domain layer on top of `ExcelBridge` + `MrServiceBridge`.

Architecture (v0.3, post-pivot):
- Reading + building tools use xlwings (via `ExcelBridge`).
- Simulation results come from `.vmrs` files, opened by `MrServiceBridge`
  (via the SDK's `MRService.dll`). No COM, no ATL, no VBA helper.
- Excel itself runs the simulation (the user presses Start or triggers
  via a cell formula); we just read the `.vmrs` output.

Everything in this file is pure Python — the actual ctypes / xlwings
calls live in the dedicated bridge modules.
"""

from __future__ import annotations

import json
import math
import re
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, replace
from datetime import datetime
from pathlib import Path
from typing import Any

from modelrisk_mcp.bridge.catalogue import FunctionCatalogue, load_catalogue
from modelrisk_mcp.bridge.charts import (
    DistributionChartResult,
    DistributionChartWriter,
    TornadoChartResult,
    TornadoChartWriter,
)
from modelrisk_mcp.bridge.excel import ExcelBridge
from modelrisk_mcp.bridge.insession import InSessionSampleReader
from modelrisk_mcp.bridge.mrservice import MrServiceBridge
from modelrisk_mcp.bridge.name_parser import (
    ExpressionName,
    LiteralName,
    extract_vose_first_arg,
)
from modelrisk_mcp.bridge.reports import (
    DriversReportBuilder,
    DriversReportResult,
    ExecutiveReportBuilder,
    ExecutiveReportResult,
    default_subtitle,
)
from modelrisk_mcp.bridge.results import (
    ResultsReader,
    correlation_matrix_from_samples,
    sensitivity_from_samples,
    simulation_result_from_samples,
)
from modelrisk_mcp.bridge.simulation import (
    SimulationController,
    SimulationRunResult,
)
from modelrisk_mcp.config import Settings
from modelrisk_mcp.errors import (
    CellReferenceError,
    ModelRiskComputationError,
    ModelRiskNotFunctionalError,
    ModelRiskNotLoadedError,
    SimulationFailedError,
)
from modelrisk_mcp.safety import (
    WriterMutex,
    append_write_log,
    extract_call_heads,
    is_vose_formula,
)
from modelrisk_mcp.schemas.distributions import InsertResult
from modelrisk_mcp.schemas.results import (
    CorrelationMatrix,
    ScenarioOutcome,
    ScenarioRun,
    ScenarioSweepResult,
    SensitivityRanking,
    SimulationResult,
)
from modelrisk_mcp.schemas.workbook import (
    CellInfo,
    CellRef,
    DistributionCell,
    ModelRiskInput,
    ModelRiskOutput,
    WorkbookSummary,
)

# Pattern for `VoseInput("foo")` or `VoseOutput("foo")` at any position
# in a formula. The captured group is the name.
_VOSE_INPUT_RE = re.compile(r'VoseInput\(\s*"((?:[^"\\]|\\.|"")*?)"\s*\)')
_VOSE_OUTPUT_RE = re.compile(r'VoseOutput\(\s*"((?:[^"\\]|\\.|"")*?)"\s*\)')

# Categories whose presence in a cell makes it a "distribution cell"
# (per spec §7.1 detection rules).
_DISTRIBUTION_CATEGORIES: frozenset[str] = frozenset({
    "continuous",
    "discrete",
    "aggregate",
    "time-series",
    "copula",
    "fitting",
    "object",
})


@dataclass(frozen=True)
class ModelRiskHealth:
    """Two-state view of whether ModelRisk is usable, plus what the
    bridge did to get there.

    - `addin_functional`: the in-Excel add-in is live — Vose worksheet
      functions resolve and simulations can run. (The thing that was
      silently failing before 0.3.2.)
    - `mrservice_ready`: MRService.dll loads — `.vmrs` result files can
      be read. Independent of the add-in.
    """

    addin_functional: bool
    mrservice_ready: bool
    action_taken: str | None = None  # what activation step fixed it
    detail: str = ""


# A cheap, always-present Vose function used to probe whether the add-in is
# live. Returns a number when loaded; an Excel error (a COM CVErr int) when not.
# MUST be SEPARATOR-FREE: a single integer argument, no comma. `Application.
# Evaluate` parses the string with the user's LOCALE separators, so a probe
# like `VoseNormal(0,1)` breaks where the decimal separator is "," (e.g.
# German/French): "0,1" is read as the single number 0.1, VoseNormal then
# gets one argument instead of two and errors — a false "add-in dead" even
# though Vose functions work fine when typed in a cell (bug: dual ModelChoice/
# ModelRisk machines on comma-decimal locales). `VosePoisson(5)` has one
# integer arg and no separator, so it parses identically in every locale.
_ADDIN_PROBE_EXPR = "VosePoisson(5)"

_ADDIN_DEAD_MESSAGE = (
    "ModelRisk doesn't appear to be live in Excel — a Vose probe function "
    "didn't return a number, and the server couldn't auto-activate the add-in. "
    "If Vose functions DO work when you type one into a cell (e.g. "
    "=VosePoisson(5)), the add-in is loaded and this is a detection problem — "
    "please report it. Otherwise, open Excel and load ModelRisk (its ribbon "
    "tab, or the Start-menu shortcut), then retry. Tip: enabling ModelRisk's "
    "'Start with Excel' setting loads it automatically every session."
)


class ModelRiskBridge:
    def __init__(
        self,
        excel: ExcelBridge,
        catalogue: FunctionCatalogue | None = None,
        results: ResultsReader | None = None,
        mrservice: MrServiceBridge | None = None,
        settings: Settings | None = None,
        writer_mutex: WriterMutex | None = None,
        simulation: SimulationController | None = None,
    ) -> None:
        self._excel = excel
        self._catalogue = catalogue or load_catalogue()
        self._mrservice = mrservice or MrServiceBridge()
        self._results = results or ResultsReader(self._mrservice)
        self._settings = settings or Settings()
        self._writer_mutex = writer_mutex or WriterMutex()
        self._simulation = simulation or SimulationController(excel)
        # No-MRService.dll fallback: reads samples from the live Excel
        # session via VoseSimValue scratch cells (bridge/insession.py).
        self._insession = InSessionSampleReader(excel)
        # Iteration count of the last run this process triggered — a
        # hint for the fallback's store-size detection (always verified
        # by probe before trusting).
        self._last_sim_iterations: int | None = None

    @property
    def catalogue(self) -> FunctionCatalogue:
        return self._catalogue

    @property
    def excel(self) -> ExcelBridge:
        return self._excel

    @property
    def results(self) -> ResultsReader:
        return self._results

    @property
    def mrservice(self) -> MrServiceBridge:
        return self._mrservice

    @property
    def simulation(self) -> SimulationController:
        return self._simulation

    # ------------------------------------------------------------------
    # ModelRisk add-in liveness (bug #38)
    # ------------------------------------------------------------------

    def probe_addin_functional(self) -> bool:
        """True if the ModelRisk add-in is live in the running Excel —
        i.e. a Vose worksheet function actually resolves rather than
        returning #NAME?. This is the real test of "is ModelRisk
        loaded", distinct from `is_modelrisk_loaded()` (which only
        checks the results-reading DLL)."""
        from modelrisk_mcp.bridge.excel import _coerce_error_value

        try:
            result = self._excel.evaluate(_ADDIN_PROBE_EXPR)
        except Exception:
            return False
        # #NAME? (function unknown → add-in not loaded) comes back as a
        # COM CVErr integer; a live add-in returns the distribution's
        # static numeric value.
        if _coerce_error_value(result) is not None:
            return False
        return isinstance(result, (int, float)) and not isinstance(result, bool)

    def ensure_modelrisk_functional(
        self, *, activate: bool = True
    ) -> ModelRiskHealth:
        """Make sure the ModelRisk add-in is live before a build or
        simulation, escalating only as far as needed:

        1. Probe — if a Vose function already resolves, done.
        2. Re-register installed ModelRisk XLLs (fixes the
           "installed but xlAutoOpen skipped" state — bug #29).
        3. Enable any ModelRisk add-in that's present but switched off
           (the "Start with Excel = off" case), then register it.
        4. Locate `ModelRisk*.xll` on disk and RegisterXLL it (the
           "never loaded this session / started via shortcut" case).
        5. Still dead → raise `ModelRiskNotFunctionalError` with an
           actionable message rather than letting a later step fail
           with an opaque COM error.

        `mrservice_ready` is reported alongside but never blocks — it's
        only needed for *reading* results, not building/simulating.
        """
        if not self._excel.is_connected():
            self._excel.connect()
        mrservice_ready = self.is_modelrisk_loaded()

        if self.probe_addin_functional():
            return ModelRiskHealth(True, mrservice_ready, None, "already live")

        if not activate:
            raise ModelRiskNotFunctionalError(_ADDIN_DEAD_MESSAGE)

        steps: list[str] = []

        # 2. Re-register XLLs that are installed but unreachable.
        registered = self._excel.register_modelrisk_xlls()
        if registered:
            steps.append(f"re-registered {', '.join(registered)}")
            if self.probe_addin_functional():
                return ModelRiskHealth(
                    True, mrservice_ready, "; ".join(steps),
                    "add-in was installed but its commands were unregistered",
                )

        # 3. Enable a ModelRisk add-in that's present but switched off.
        flipped = self._excel.enable_excel_addin(
            lambda info: "modelrisk" in info["name"].lower() and "-ui-" not in info["name"].lower()
        )
        if flipped:
            steps.append(f"enabled add-in {', '.join(flipped)}")
            self._excel.register_modelrisk_xlls()
            if self.probe_addin_functional():
                return ModelRiskHealth(
                    True, mrservice_ready, "; ".join(steps),
                    "add-in was present but not set to load with Excel",
                )

        # 4. Last resort — find the XLL on disk and register it.
        for path in self._excel.find_modelrisk_xll_paths():
            if self._excel.register_xll(path):
                steps.append(f"registered {path}")
                if self.probe_addin_functional():
                    return ModelRiskHealth(
                        True, mrservice_ready, "; ".join(steps),
                        "add-in was not loaded; registered it from disk",
                    )

        # 5. Couldn't make it functional. Enumerate the running Excel
        # instances in the error: with several Excels up, the probe may
        # simply be looking at the wrong PROCESS (ModelRisk's shortcut
        # can spawn a second Excel), and without the PID table users
        # chase phantom locale/licence faults instead of the mismatch.
        raise ModelRiskNotFunctionalError(
            _ADDIN_DEAD_MESSAGE
            + (f" (attempted: {'; '.join(steps)})" if steps else "")
            + self._describe_instances()
        )

    def _describe_instances(self) -> str:
        try:
            instances = self._excel.attachable_instances()
        except Exception:
            return ""
        if len(instances) < 2:
            return ""
        rows = []
        any_live = False
        for i in instances:
            state = "ModelRisk LIVE" if i.get("modelrisk_functional") else "no add-in"
            any_live = any_live or bool(i.get("modelrisk_functional"))
            books = ", ".join(i.get("workbooks") or []) or "(no workbook)"
            rows.append(f"PID {i.get('pid')}: {books} — {state}")
        text = " Running Excel instances: " + " | ".join(rows) + "."
        if any_live:
            text += (
                " A LIVE ModelRisk instance exists but the server probed a "
                "different Excel process — close the extra instance(s) or "
                "open your workbook in the live one, then retry."
            )
        return text

    def health(self) -> ModelRiskHealth:
        """Non-mutating health snapshot — probe only, no activation.
        Used by diagnostics so a report never side-effects the add-in
        state."""
        if not self._excel.is_connected():
            self._excel.connect()
        return ModelRiskHealth(
            addin_functional=self.probe_addin_functional(),
            mrservice_ready=self.is_modelrisk_loaded(),
            action_taken=None,
            detail="probe only",
        )

    # ------------------------------------------------------------------
    # Analytic distribution math — evaluate Vose worksheet functions
    # without running a simulation. `VoseProb` / `VosePercentile` /
    # `VoseMean` etc. are deterministic, so `Application.Evaluate`
    # returns the exact value for an inline distribution-object
    # expression. No cells are written (read-only, non-destructive).
    # ------------------------------------------------------------------
    def evaluate_number(self, expr: str) -> float:
        """Evaluate a Vose worksheet expression and return a float.

        Ensures the add-in is live first, then evaluates. Raises
        `ModelRiskComputationError` if ModelRisk returns an Excel error
        (`#VALUE!`, `#NAME?`) or a non-numeric result (e.g. an error
        string like 'parameter must be a valid Fit Object')."""
        from modelrisk_mcp.bridge.excel import _coerce_error_value

        self.ensure_modelrisk_functional()
        raw = self._excel.evaluate(expr)
        err = _coerce_error_value(raw)
        if err is not None:
            raise ModelRiskComputationError(f"{expr} -> {err}")
        if isinstance(raw, bool) or not isinstance(raw, (int, float)):
            raise ModelRiskComputationError(f"{expr} -> {raw!r}")
        return float(raw)

    @contextmanager
    def _scratch_sheet(self, workbook: str | None = None) -> Iterator[tuple[Any, Any]]:
        """Add a throwaway worksheet, yield `(app, sheet)`, and always
        delete it. Used for computations that need real cells (array
        functions, fit-object references) without touching the user's
        data. Suppresses the delete-confirmation alert."""
        app = self._excel._ensure()
        book = app.books[workbook] if workbook else app.books.active
        prev_alerts = app.api.DisplayAlerts
        app.api.DisplayAlerts = False
        sht = book.sheets.add("_mrmcp_tmp")
        try:
            yield app, sht
        finally:
            sht.delete()
            app.api.DisplayAlerts = prev_alerts

    def evaluate_object_metrics(
        self,
        object_formula: str,
        metric_templates: list[str],
        *,
        workbook: str | None = None,
    ) -> list[float | None]:
        """Write a distribution-object formula into a scratch cell, then
        evaluate each metric template against it. Templates use `{obj}`
        for the object cell, e.g. `"VoseMean({obj})"` or
        `"VosePercentile({obj},0.99)"`. A fit object is not a plain
        value — it must be referenced from a cell — so the inline
        `evaluate_number` path can't be used here. Returns one value per
        template (None where the metric didn't evaluate to a number)."""
        self.ensure_modelrisk_functional()
        obj_f = object_formula if object_formula.startswith("=") else "=" + object_formula
        with self._scratch_sheet(workbook) as (app, sht):
            sht.range("A1").formula = obj_f
            cells = []
            for i, tmpl in enumerate(metric_templates):
                cell = sht.range((i + 1, 2))
                cell.formula = "=" + tmpl.format(obj="A1")
                cells.append(cell)
            app.api.CalculateFull()
            out: list[float | None] = []
            for cell in cells:
                v = cell.value
                out.append(float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None)
        return out

    def correlation_matrix_of_data(
        self,
        data_range: str,
        n_vars: int,
        *,
        data_in_rows: bool = False,
        workbook: str | None = None,
    ) -> tuple[list[list[float]], list[list[float]], bool]:
        """Compute the rank-order correlation matrix of a data range via
        `VoseCorrMatrix`, and its nearest valid (positive-semidefinite)
        matrix via `VoseValidCorrmat`.

        `data_range` is sheet-qualified; `n_vars` is the number of
        variables (columns when data is in columns). Both are array
        functions, so they are entered CSE-style into a scratch sheet.
        Returns `(matrix, nearest_valid, is_valid)` where `is_valid` is
        True when the data matrix already equals its nearest valid one
        (within tolerance)."""
        self.ensure_modelrisk_functional()
        dir_flag = "TRUE" if data_in_rows else "FALSE"

        def _as_matrix(raw: Any) -> list[list[float]]:
            # xlwings returns a scalar for 1x1, a flat list for a single
            # row/col, and a list-of-lists for n>=2 x n>=2.
            if not isinstance(raw, list):
                return [[float(raw)]]
            if raw and not isinstance(raw[0], list):
                return [[float(x) for x in raw]]
            return [[float(x) for x in row] for row in raw]

        with self._scratch_sheet(workbook) as (app, sht):
            corr = sht.range((1, 1), (n_vars, n_vars))
            corr.api.FormulaArray = f"=VoseCorrMatrix({data_range},{dir_flag})"
            valid = sht.range((1, n_vars + 2), (n_vars, 2 * n_vars + 1))
            valid.api.FormulaArray = f"=VoseValidCorrmat({corr.address})"
            app.api.CalculateFull()
            matrix = _as_matrix(corr.value)
            nearest = _as_matrix(valid.value)

        is_valid = all(
            abs(matrix[i][j] - nearest[i][j]) < 1e-9
            for i in range(len(matrix))
            for j in range(len(matrix[i]))
        )
        return matrix, nearest, is_valid

    def fit_and_rank(
        self,
        data_range: str,
        families: list[str],
        *,
        workbook: str | None = None,
        uncertainty: bool = False,
    ) -> tuple[list[dict[str, Any]], list[dict[str, str]], int]:
        """Fit each family to `data_range` and return its AIC/SIC/HQIC.

        `data_range` must be sheet-qualified (e.g. `Sheet1!$A$1:$A$60`)
        because the scoring runs on a transient scratch sheet. A fit
        object is not a plain value — `VoseAIC` needs it *referenced
        from a cell* — so we write `Vose<Family>FitObject(range)` into a
        throwaway sheet, score it, and delete the sheet.

        Returns `(scored, skipped, sample_size)`; `scored` is a list of
        `{family, aic, sic, hqic}` dicts (unranked), `skipped` is a list
        of `{family, reason}`."""
        self.ensure_modelrisk_functional()
        unc = "TRUE" if uncertainty else "FALSE"

        valid: list[str] = []
        skipped: list[dict[str, str]] = []
        for fam in families:
            if f"Vose{fam}FitObject" in self._catalogue:
                valid.append(fam)
            else:
                skipped.append(
                    {"family": fam, "reason": "no Vose<Family>FitObject in catalogue"}
                )

        scored: list[dict[str, Any]] = []
        sample_size = 0
        if valid:
            with self._scratch_sheet(workbook) as (app, sht):
                sht.range("F1").formula = f"=COUNT({data_range})"
                for i, fam in enumerate(valid):
                    r = i + 1
                    sht.range((r, 1)).formula = (
                        f"=Vose{fam}FitObject({data_range},{unc})"
                    )
                    sht.range((r, 2)).formula = f"=VoseAIC(A{r})"
                    sht.range((r, 3)).formula = f"=VoseSIC(A{r})"
                    sht.range((r, 4)).formula = f"=VoseHQIC(A{r})"
                app.api.CalculateFull()
                try:
                    sample_size = int(sht.range("F1").value or 0)
                except (TypeError, ValueError):
                    sample_size = 0
                for i, fam in enumerate(valid):
                    r = i + 1
                    aic = sht.range((r, 2)).value
                    sic = sht.range((r, 3)).value
                    hqic = sht.range((r, 4)).value
                    if all(isinstance(v, (int, float)) for v in (aic, sic, hqic)):
                        scored.append(
                            {
                                "family": fam,
                                "aic": float(aic),
                                "sic": float(sic),
                                "hqic": float(hqic),
                            }
                        )
                    else:
                        reason = next(
                            (str(v) for v in (aic, sic, hqic) if not isinstance(v, (int, float))),
                            "fit failed",
                        )
                        skipped.append({"family": fam, "reason": reason})

        return scored, skipped, sample_size

    def fit_and_rank_copulas(
        self,
        data_range: str,
        families: list[str],
        *,
        data_in_rows: bool = False,
        workbook: str | None = None,
        uncertainty: bool = False,
    ) -> tuple[list[dict[str, Any]], list[dict[str, str]], int]:
        """Fit each copula `family` to a multi-column `data_range` and
        return its AIC/SIC/HQIC — the dependence structure fitted *from
        data*, ranked like distributions.

        Mirrors `fit_and_rank` exactly, but the copula fit-object
        functions take a `Data_In_Rows` flag as well as the uncertainty
        flag: `Vose<Family>FitObject(range, data_in_rows, uncertainty)`.
        `family` names are catalogue stems like `CopulaMultiClayton`
        (the tool passes the Multi* families, which handle any n>=2).

        `data_range` must be sheet-qualified. Returns
        `(scored, skipped, cell_count)` where `cell_count` is the total
        numeric cell count (the caller divides by the variable count to
        get the joint-observation row count)."""
        self.ensure_modelrisk_functional()
        unc = "TRUE" if uncertainty else "FALSE"
        dir_flag = "TRUE" if data_in_rows else "FALSE"

        valid: list[str] = []
        skipped: list[dict[str, str]] = []
        for fam in families:
            if f"Vose{fam}FitObject" in self._catalogue:
                valid.append(fam)
            else:
                skipped.append(
                    {"family": fam, "reason": "no Vose<Family>FitObject in catalogue"}
                )

        scored: list[dict[str, Any]] = []
        cell_count = 0
        if valid:
            with self._scratch_sheet(workbook) as (app, sht):
                sht.range("F1").formula = f"=COUNT({data_range})"
                for i, fam in enumerate(valid):
                    r = i + 1
                    sht.range((r, 1)).formula = (
                        f"=Vose{fam}FitObject({data_range},{dir_flag},{unc})"
                    )
                    sht.range((r, 2)).formula = f"=VoseAIC(A{r})"
                    sht.range((r, 3)).formula = f"=VoseSIC(A{r})"
                    sht.range((r, 4)).formula = f"=VoseHQIC(A{r})"
                app.api.CalculateFull()
                try:
                    cell_count = int(sht.range("F1").value or 0)
                except (TypeError, ValueError):
                    cell_count = 0
                for i, fam in enumerate(valid):
                    r = i + 1
                    aic = sht.range((r, 2)).value
                    sic = sht.range((r, 3)).value
                    hqic = sht.range((r, 4)).value
                    if all(
                        isinstance(v, (int, float)) and not isinstance(v, bool)
                        for v in (aic, sic, hqic)
                    ):
                        scored.append(
                            {
                                "family": fam,
                                "aic": float(aic),
                                "sic": float(sic),
                                "hqic": float(hqic),
                            }
                        )
                    else:
                        reason = next(
                            (str(v) for v in (aic, sic, hqic)
                             if not isinstance(v, (int, float))),
                            "fit failed",
                        )
                        skipped.append({"family": fam, "reason": reason})

        return scored, skipped, cell_count

    def fit_and_rank_time_series(
        self,
        data_range: str,
        families: list[str],
        *,
        workbook: str | None = None,
    ) -> tuple[list[dict[str, Any]], list[dict[str, str]], int]:
        """Fit each time-series `family` to a historical `data_range`
        and return its AIC/SIC/HQIC — the deferred task #127 capability.

        The original deferral blamed a 'wizard context' ABI dependency,
        but a live spike (2026-07-05) showed the real blockers were the
        phantom OutputSize catalogue parameter and missing CSE array
        entry — both fixed in 0.3.9. `=VoseTime<Fam>FitObject(range)` in
        a plain cell returns a valid fitted object and `VoseAIC/SIC/
        HQIC` score it, exactly like distribution fitting.

        `family` names are stems like 'GBM', 'AR1', 'GARCH' (mapped to
        VoseTime<Fam>FitObject). `data_range` must be sheet-qualified.
        Returns `(scored, skipped, sample_size)`."""
        self.ensure_modelrisk_functional()

        valid: list[str] = []
        skipped: list[dict[str, str]] = []
        for fam in families:
            if f"VoseTime{fam}FitObject" in self._catalogue:
                valid.append(fam)
            else:
                skipped.append(
                    {"family": fam,
                     "reason": "no VoseTime<Family>FitObject in catalogue"}
                )

        scored: list[dict[str, Any]] = []
        sample_size = 0
        if valid:
            with self._scratch_sheet(workbook) as (app, sht):
                sht.range("F1").formula = f"=COUNT({data_range})"
                for i, fam in enumerate(valid):
                    r = i + 1
                    sht.range((r, 1)).formula = (
                        f"=VoseTime{fam}FitObject({data_range})"
                    )
                    sht.range((r, 2)).formula = f"=VoseAIC(A{r})"
                    sht.range((r, 3)).formula = f"=VoseSIC(A{r})"
                    sht.range((r, 4)).formula = f"=VoseHQIC(A{r})"
                app.api.CalculateFull()
                try:
                    sample_size = int(sht.range("F1").value or 0)
                except (TypeError, ValueError):
                    sample_size = 0
                for i, fam in enumerate(valid):
                    r = i + 1
                    aic = sht.range((r, 2)).value
                    sic = sht.range((r, 3)).value
                    hqic = sht.range((r, 4)).value
                    if all(
                        isinstance(v, (int, float)) and not isinstance(v, bool)
                        for v in (aic, sic, hqic)
                    ):
                        scored.append(
                            {"family": fam, "aic": float(aic),
                             "sic": float(sic), "hqic": float(hqic)}
                        )
                    else:
                        reason = next(
                            (str(v) for v in (aic, sic, hqic)
                             if not isinstance(v, (int, float))),
                            "fit failed",
                        )
                        skipped.append({"family": fam, "reason": reason})

        return scored, skipped, sample_size

    # ------------------------------------------------------------------
    # Run sim — wraps SimulationController + auto-pins the resulting
    # .vmrs as the active source so subsequent get_simulation_results
    # finds it without further setup.
    # ------------------------------------------------------------------

    def run_simulation(
        self,
        workbook: str | None = None,
        *,
        samples: int = 1000,
        seed: int = 1,
        save_to: str | None = None,
        engine: str = "classic",
    ) -> SimulationRunResult:
        # Read-only mode blocks simulations too: a run mutates workbook
        # state (recalculation, frozen samples on failure) and writes a
        # .vmrs next to the user's file. Checked here directly (not via
        # the Excel bridge) so mocked bridges in tests aren't required
        # to carry the guard.
        from modelrisk_mcp.config import read_only_active
        from modelrisk_mcp.errors import ReadOnlyModeError

        if read_only_active(self._settings):
            raise ReadOnlyModeError(
                "Refusing to run a simulation: the server is in read-only "
                "mode (--read-only / MODELRISK_MCP_READ_ONLY). Reading and "
                "analysis tools still work."
            )
        # Bug #20 fix: capture the list of VoseOutput names BEFORE the
        # simulation so we can verify at least one ended up registered
        # in the .vmrs afterwards. Without this, run_simulation
        # reports success on simulations where ModelRisk's
        # post-simulation phase quietly failed — leaving the .vmrs
        # missing output metadata and every downstream reader unable
        # to find anything.
        resolved_workbook = (
            workbook if workbook else self._excel.get_active_workbook().name
        )
        # Bug #38: make sure the ModelRisk add-in is actually live before
        # we trigger the XLL simulation command. If it isn't loaded (e.g.
        # "Start with Excel" is off), this auto-activates it or raises a
        # clear, actionable error instead of failing later with an opaque
        # "macro may not be available".
        self.ensure_modelrisk_functional()
        expected_output_names: list[str] = []
        try:
            expected_output_names = [
                o.name for o in self.list_outputs(resolved_workbook)
            ]
        except Exception:
            # Scanner failure shouldn't abort the sim — but we lose
            # the ability to verify outputs. The .vmrs-existence
            # check downstream is still in force.
            pass

        # Bug #33 (alpha.32): pass empty `output_names` to the XLL
        # command and let it scan the workbook itself.
        #
        # The alpha.18 fix had pre-populated this list from
        # `list_outputs()` based on the hypothesis that the XLL
        # needed names to register outputs. Round-7 testing on the
        # `Inputs Outputs.xlsx` Vose sample revealed that hypothesis
        # was wrong: the XLL uses `output_names` as a *filter* — pass
        # empty → register every VoseOutput; pass a list → register
        # only those that match the list. So when alpha.18 passed
        # the scanner's partial prefix for an expression-based name
        # like `VoseOutput("prefix "&B8&" suffix")`, the runtime-
        # evaluated name didn't match the prefix and NOTHING got
        # registered — strictly worse than the empty-filter
        # behaviour.
        #
        # What we believed broke originally (alpha.17 era) was almost
        # certainly bug #29 (XLL commands not registered), which
        # `ensure_modelrisk_functional()` above now covers: it
        # registers the add-in only when a Vose function does not
        # resolve, never on a live one. With #29 fixed, the XLL's
        # auto-scan behaviour works correctly. Dropping the alpha.18
        # pre-populate makes expression-named outputs register too.
        #
        # Post-condition verification (below, and Turbo's output check)
        # only checks names we can statically resolve — ExpressionName
        # outputs (alpha.31) have a runtime-computed name we can't
        # predict, so we filter them out of the check. With the alpha.32
        # XLL-scan change above, expression outputs DO register in the
        # .vmrs — but we still can't look them up by name from the
        # workbook side, so we trust the bridge-side absence of
        # post-condition error to mean "expression outputs are
        # there too, the user just needs to use list_vmrs_variables
        # to discover their runtime names".
        verifiable_names = [
            n for n in expected_output_names
            if n and not n.endswith("…")  # "…" marker for dynamic
            and n != "<dynamic name>"
        ]
        result = self._simulation.run_simulation(
            workbook_name=workbook,
            samples=samples,
            seed=seed,
            save_to=save_to,
            engine=engine,
        )
        if result.engine == "turbo":
            result = self._check_turbo_outputs(result, verifiable_names, seed=seed)
        # Pin the produced file so the existing reader tools find it.
        self._results.set_active_vmrs(result.vmrs_path)
        # Remember the run size — the in-session fallback uses it as a
        # (probe-verified) hint for how many iterations to extract.
        self._last_sim_iterations = result.iterations

        if verifiable_names:
            try:
                self._verify_simulation_post_conditions(
                    result.vmrs_path, verifiable_names,
                )
            except SimulationFailedError:
                try:
                    self._excel.recalculate_workbook(resolved_workbook)
                except Exception:
                    pass
                raise
        return result

    def _check_turbo_outputs(
        self, result: SimulationRunResult, names: list[str], *, seed: int,
    ) -> SimulationRunResult:
        """Turbo gives NaN, with no warning, for some uses of functions its
        own check passes: VoseLognormalAlt with four arguments, FitP with
        uncertainty, VoseSixSigma* among them (Turbo audit of ModelRisk's
        example models, 2026-10-03). A Turbo run whose outputs hold NaN is
        repeated with the classic engine, into the same file."""
        lost = self._outputs_without_values(result.vmrs_path, names)
        if lost is None:
            return replace(result, note=_joined(
                result.note,
                "Turbo's outputs could not be checked for the NaN values it "
                "gives, without warning, for some functions; compare with "
                "engine='classic' before relying on them.",
            ))
        if not lost:
            return result
        shown = ", ".join(repr(name) for name in lost[:5])
        if len(lost) > 5:
            shown += f" and {len(lost) - 5} more"
        classic = self._simulation.run_simulation(
            workbook_name=result.workbook_name,
            samples=result.iterations,
            seed=seed,
            save_to=result.vmrs_path,
        )
        return replace(classic, note=_joined(
            f"Turbo returned NaN values for {shown}, so the run was "
            "repeated with the classic engine.",
            classic.note,
        ))

    def _outputs_without_values(
        self, vmrs_path: str, names: list[str],
    ) -> list[str] | None:
        """The outputs among `names` that hold a NaN, or no value at all, in
        the `.vmrs`. None when that cannot be told: no names to look up, or
        the file cannot be read."""
        if not names:
            return None
        lost: list[str] = []
        try:
            with self._mrservice.open_vmrs(vmrs_path) as handle:
                for name in names:
                    try:
                        var_id = handle.lookup_var_id(name)
                    except SimulationFailedError:
                        continue  # a pathological name; not a verdict
                    if var_id is None:
                        continue  # missing outputs are the check below
                    samples = handle.get_samples(var_id)
                    if not samples or not all(map(math.isfinite, samples)):
                        lost.append(name)
        except (ModelRiskNotLoadedError, SimulationFailedError, OSError):
            return None
        return lost

    def _verify_simulation_post_conditions(
        self, vmrs_path: str, expected_output_names: list[str],
    ) -> None:
        """Open the produced .vmrs and confirm at least one of the
        workbook's VoseOutput names resolves to a var_id. That's the
        cheapest available proof that ModelRisk's post-simulation
        phase actually wrote output metadata (vs. the bug #20
        symptom: sim completes, .vmrs is created, but no outputs are
        registered)."""
        try:
            with self._mrservice.open_vmrs(vmrs_path) as handle:
                for name in expected_output_names:
                    try:
                        if handle.lookup_var_id(name) is not None:
                            return  # post-condition satisfied
                    except SimulationFailedError:
                        # lookup_var_id can raise on pathological names;
                        # one bad name doesn't condemn the whole sim.
                        continue
        except ModelRiskNotLoadedError:
            # No MRService.dll on this machine — the .vmrs can't be
            # opened for verification, but that says nothing about the
            # run itself (the file was produced; results are also
            # readable in-session via the VoseSimValue fallback).
            # Failing here would turn every successful no-DLL run into
            # a bogus "file may be incomplete or corrupt" error.
            return
        except SimulationFailedError:
            raise
        except Exception as exc:
            raise SimulationFailedError(
                f"Simulation completed but the produced .vmrs at "
                f"{vmrs_path!r} could not be opened for verification: "
                f"{exc!s}. The file may be incomplete or corrupt."
            ) from exc
        raise SimulationFailedError(
            f"Simulation completed but the produced .vmrs at "
            f"{vmrs_path!r} does not register any of the expected "
            f"VoseOutput names: {expected_output_names!r}. This is the "
            f"signature of ModelRisk's post-simulation phase crashing "
            f"silently (the sim ran but the output metadata didn't "
            f"persist). The workbook may also be left with VoseOutput "
            f"cells stuck on sample values rather than deterministic "
            f"ones — run `restore_deterministic_state` to recover, then "
            f"retry the simulation."
        )

    def restore_deterministic_state(
        self, workbook: str | None = None,
    ) -> dict[str, Any]:
        """Recalculate the workbook to clear any VoseOutput cells that
        are stuck on sample values from a previous run.

        Recovery path for bug #21: when `run_simulation` fails post-
        condition (#20), the workbook's VoseOutput cells often retain
        the final per-iteration sample instead of the deterministic
        value. Subsequent reads (`list_modelrisk_outputs`,
        `find_hard_coded_inputs`) would then return misleading
        `current_value`s. A full recalculation restores the
        deterministic state by re-evaluating every formula."""
        resolved_workbook = (
            workbook if workbook else self._excel.get_active_workbook().name
        )
        self._excel.recalculate_workbook(resolved_workbook)
        return {
            "workbook_name": resolved_workbook,
            "recalculated": True,
        }

    # ------------------------------------------------------------------
    # Environment checks
    # ------------------------------------------------------------------

    def is_modelrisk_loaded(self) -> bool:
        """True if MRService.dll can be loaded and activated. The DLL is
        what we use to read `.vmrs` files; if this returns False, the
        results-reading tools won't work."""
        try:
            self._mrservice.ensure_ready()
        except Exception:
            return False
        return True

    # ------------------------------------------------------------------
    # Reading tools (§7.1)
    # ------------------------------------------------------------------

    def list_inputs(self, workbook: str) -> list[ModelRiskInput]:
        result: list[ModelRiskInput] = []
        for cell in self._excel.iterate_cells(workbook):
            if not _is_live_formula(cell.formula):
                continue
            name = self._resolve_vose_name(
                cell.formula, "VoseInput", workbook, cell.ref.sheet,
            )
            if name is None:
                continue
            result.append(
                ModelRiskInput(
                    ref=cell.ref,
                    name=name,
                    formula=cell.formula,
                    current_value=_coerce_displayable(cell.value),
                )
            )
        return result

    def list_outputs(self, workbook: str) -> list[ModelRiskOutput]:
        result: list[ModelRiskOutput] = []
        for cell in self._excel.iterate_cells(workbook):
            if not _is_live_formula(cell.formula):
                continue
            name = self._resolve_vose_name(
                cell.formula, "VoseOutput", workbook, cell.ref.sheet,
            )
            if name is None:
                continue
            result.append(
                ModelRiskOutput(
                    ref=cell.ref,
                    name=name,
                    formula=cell.formula,
                    current_value=_coerce_displayable(cell.value),
                )
            )
        return result

    def _resolve_vose_name(
        self,
        formula: str,
        wrapper: str,
        workbook: str,
        same_sheet: str,
    ) -> str | None:
        """Extract and resolve a Vose wrapper's name argument.

        Handles all three forms:
          - `VoseInput("WidgetCost")`         → "WidgetCost"
          - `VoseInput(A5)`                   → reads A5
          - `VoseInput("prefix "&B8)`         → returns the static
            prefix (post-alpha.31 ExpressionName). The runtime-
            computed name is unknown but at least the user sees
            "Total net revenue from " in `list_outputs` instead of
            the cell disappearing entirely.

        Returns None if the wrapper isn't present, the form is
        unrecognized, or the referenced cell is empty / unreadable.
        """
        arg = extract_vose_first_arg(formula, wrapper)
        if arg is None:
            return None
        if isinstance(arg, LiteralName):
            return _unescape_excel_string(arg.name)
        if isinstance(arg, ExpressionName):
            # Show the partial prefix so the user knows the cell exists
            # and roughly what it's called. Marker syntax `prefix…`
            # makes it obvious this is a dynamic name, not a literal.
            prefix = _unescape_excel_string(arg.static_prefix).rstrip()
            return f"{prefix}…" if prefix else "<dynamic name>"
        # CellRefName — read the target cell to get the actual name.
        target_sheet = arg.sheet or same_sheet
        try:
            target = self._excel.get_cell(workbook, target_sheet, arg.cell)
        except Exception:
            return None
        value = target.value
        if value is None:
            return None
        text = str(value).strip()
        return text or None

    def list_distributions(
        self, workbook: str, *, sheet: str | None = None
    ) -> list[DistributionCell]:
        result: list[DistributionCell] = []
        for cell in self._excel.iterate_cells(workbook, sheet=sheet):
            if not _is_live_formula(cell.formula):
                continue
            dist_head = self._first_distribution_head(cell.formula)
            if dist_head is None:
                continue
            # Wrapper-presence flags now cover both literal AND cell-ref
            # name forms — we don't need to resolve the name here, just
            # know whether the wrapper exists in the formula.
            has_input = (
                extract_vose_first_arg(cell.formula, "VoseInput") is not None
            )
            has_output = (
                extract_vose_first_arg(cell.formula, "VoseOutput") is not None
            )
            result.append(
                DistributionCell(
                    ref=cell.ref,
                    function_name=dist_head,
                    parameters=self._extract_top_level_args(cell.formula, dist_head),
                    has_input_wrapper=has_input,
                    has_output_wrapper=has_output,
                    formula=cell.formula,
                )
            )
        return result

    def get_workbook_summary(self, workbook: str) -> WorkbookSummary:
        wb_info = next(
            (w for w in self._excel.list_workbooks() if w.name == workbook),
            None,
        )
        sheets = list(wb_info.sheets) if wb_info else []
        input_count = 0
        output_count = 0
        distribution_count = 0
        formula_cell_count = 0
        numeric_cell_count = 0
        for cell in self._excel.iterate_cells(workbook):
            # Bug #27: only count cells whose .Formula starts with `=`
            # as actual formulas. xlwings returns the text content in
            # .Formula for text cells, which would otherwise count as
            # formulas (and shadow the numeric_cell_count for the
            # cells that hold numbers).
            is_real_formula = (
                bool(cell.formula) and cell.formula.lstrip().startswith("=")
            )
            if is_real_formula:
                formula_cell_count += 1
                # Use the parser so cell-ref name forms count too.
                if extract_vose_first_arg(cell.formula, "VoseInput") is not None:
                    input_count += 1
                if extract_vose_first_arg(cell.formula, "VoseOutput") is not None:
                    output_count += 1
                if self._first_distribution_head(cell.formula) is not None:
                    distribution_count += 1
            elif isinstance(cell.value, (int, float)) and not isinstance(
                cell.value, bool
            ):
                numeric_cell_count += 1
        return WorkbookSummary(
            workbook=workbook,
            sheets=sheets,
            input_count=input_count,
            output_count=output_count,
            distribution_count=distribution_count,
            formula_cell_count=formula_cell_count,
            numeric_cell_count=numeric_cell_count,
            modelrisk_loaded=self.is_modelrisk_loaded(),
        )

    def find_hard_coded_inputs(self, workbook: str) -> list[CellRef]:
        """Locate numeric cells referenced by at least one formula.

        Bug #27 (alpha.25): xlwings returns the cell's text content
        in `.Formula` even for non-formula cells — so a cell holding
        the label "Total Revenue" comes back as formula="Total
        Revenue", which the previous `if cell.formula:` check
        misclassified as a formula. On models with text labels every
        cell got bucketed as formula, no numeric inputs were
        candidates, and the function returned [] — silently broken
        on exactly the workbooks where it's most useful (the
        "convert this Excel model" workflow). Fix: a cell counts as
        a formula only when its `.Formula` starts with `=`.
        """
        numeric_cells: dict[str, CellInfo] = {}
        formula_cells: list[CellInfo] = []
        for cell in self._excel.iterate_cells(workbook):
            if cell.formula and cell.formula.lstrip().startswith("="):
                formula_cells.append(cell)
            elif isinstance(cell.value, (int, float)) and not isinstance(
                cell.value, bool
            ):
                key = f"{cell.ref.sheet}!{cell.ref.cell}"
                numeric_cells[key] = cell
        if not numeric_cells:
            return []
        referenced: set[str] = set()
        ref_token_re = re.compile(
            r"(?:(?P<sheet>[A-Za-z_][\w]*)!)?\$?(?P<col>[A-Z]+)\$?(?P<row>\d+)"
        )
        for fc in formula_cells:
            for m in ref_token_re.finditer(fc.formula):
                sheet = m.group("sheet") or fc.ref.sheet
                token = f"{sheet}!{m.group('col')}{m.group('row')}"
                referenced.add(token)
        return [
            cell.ref for key, cell in numeric_cells.items() if key in referenced
        ]

    # ------------------------------------------------------------------
    # Results (read .vmrs via MRService.dll)
    # ------------------------------------------------------------------

    def get_simulation_results(
        self,
        workbook: str | None = None,
        output_names: list[str] | None = None,
        *,
        percentiles: tuple[float, ...] | None = None,
    ) -> list[SimulationResult]:
        wb_path, names = self._resolve_workbook_and_outputs(
            workbook, output_names
        )
        try:
            if percentiles is not None:
                return self._results.get_simulation_results(
                    wb_path, names, percentiles=percentiles
                )
            return self._results.get_simulation_results(wb_path, names)
        except ModelRiskNotLoadedError as dll_exc:
            samples_map = self._insession_samples(workbook, names, dll_exc)
            if percentiles is not None:
                return [
                    simulation_result_from_samples(name, samples, percentiles)
                    for name, samples in samples_map.items()
                ]
            return [
                simulation_result_from_samples(name, samples)
                for name, samples in samples_map.items()
            ]

    def get_correlation_matrix(
        self,
        workbook: str | None = None,
        names: list[str] | None = None,
    ) -> CorrelationMatrix:
        wb_path, resolved_names = self._resolve_workbook_and_outputs(
            workbook, names, include_inputs=True
        )
        try:
            return self._results.get_correlation_matrix(
                wb_path, resolved_names
            )
        except ModelRiskNotLoadedError as dll_exc:
            samples_map = self._insession_samples(
                workbook, resolved_names, dll_exc, include_inputs=True
            )
            return correlation_matrix_from_samples(
                [(n, s) for n, s in samples_map.items()]
            )

    def build_drivers_report(
        self,
        output_name: str,
        *,
        workbook: str | None = None,
        title: str | None = None,
        subtitle: str | None = None,
        sheet_name: str = "Drivers_Report",
    ) -> DriversReportResult:
        """Render a single-sheet sensitivity report that explains the
        tornado in plain English: key findings, driver ranking table,
        a 'how to read this chart' panel, and tiered recommendations.
        """
        wb_name = workbook or self._excel.get_active_workbook().name

        # Fetch sensitivity + iteration count (fallback-aware: works
        # without MRService.dll via the in-session reader).
        sensitivity = self.get_sensitivity_ranking(output_name, wb_name)

        if not self._excel.is_connected():
            self._excel.connect()
        app = self._excel._app
        assert app is not None
        book = app.books[wb_name]
        return DriversReportBuilder.build(
            book,
            sheet_name=sheet_name,
            output_name=output_name,
            sensitivity=sensitivity,
            iterations=sensitivity.iterations,
            title=title,
            subtitle=subtitle,
        )

    def build_executive_report(
        self,
        primary_output: str,
        *,
        workbook: str | None = None,
        title: str | None = None,
        subtitle: str | None = None,
        secondary_outputs: list[str] | None = None,
        contingency_percentile: float = 0.90,
        top_drivers: int = 5,
        sheet_name: str = "Executive_Report",
    ) -> ExecutiveReportResult:
        """Render a single-sheet decision-maker dashboard for one
        primary output (with optional secondary outputs in the stats
        table). Gathers all the data via existing read methods, then
        hands off to `ExecutiveReportBuilder.build`."""
        wb_name = workbook or self._excel.get_active_workbook().name

        # Gather: stats for primary + secondary, raw samples for the
        # histogram, sensitivity ranking for the tornado.
        all_outputs = [primary_output, *list(secondary_outputs or [])]
        stats = self.get_simulation_results(wb_name, all_outputs)
        results_by_name = {r.output_name: r for r in stats}
        if primary_output not in results_by_name:
            raise SimulationFailedError(
                f"Primary output {primary_output!r} not found in the "
                "active simulation results. Run a simulation first or "
                "check the output name."
            )
        primary_result = results_by_name[primary_output]
        secondary_results = [
            results_by_name[name] for name in (secondary_outputs or [])
            if name in results_by_name
        ]

        # Raw samples for the histogram (fallback-aware).
        primary_samples = self.get_samples(
            primary_output, wb_name, max_n=10_000
        )

        # Sensitivity — fallback-aware.
        sensitivity = self.get_sensitivity_ranking(primary_output, wb_name)

        # Default title / subtitle if not provided.
        effective_title = title or f"Simulation Report — {primary_output}"
        effective_subtitle = subtitle or default_subtitle(
            samples=primary_result.iterations,
        )

        # Render.
        if not self._excel.is_connected():
            self._excel.connect()
        app = self._excel._app
        assert app is not None
        book = app.books[wb_name]
        return ExecutiveReportBuilder.build(
            book,
            sheet_name=sheet_name,
            title=effective_title,
            subtitle=effective_subtitle,
            primary_output=primary_output,
            primary_result=primary_result,
            primary_samples=primary_samples,
            sensitivity=sensitivity,
            secondary_results=secondary_results,
            contingency_percentile=contingency_percentile,
            top_drivers=top_drivers,
        )

    def create_tornado_chart(
        self,
        output_name: str,
        workbook: str | None = None,
        *,
        sheet_name: str | None = None,
    ) -> TornadoChartResult:
        """Render a tornado chart of input sensitivity for `output_name`.

        Reuses the existing `get_sensitivity_ranking` machinery for the
        data; writes the sorted table + a native Excel BarClustered
        chart to a new sheet via `TornadoChartWriter`. Idempotent — if
        the target sheet already exists, it's replaced."""
        wb_name = workbook or self._excel.get_active_workbook().name
        ranking = self.get_sensitivity_ranking(output_name, wb_name)
        # Force a connect if we haven't yet (the chart writer needs the
        # raw xlwings book handle, not just bridge methods).
        if not self._excel.is_connected():
            self._excel.connect()
        app = self._excel._app  # bridge-internal access
        assert app is not None  # connect() guarantees this
        book = app.books[wb_name]
        return TornadoChartWriter.write(
            book, output_name, ranking.entries, sheet_name=sheet_name
        )

    def create_histogram_chart(
        self,
        output_name: str,
        workbook: str | None = None,
        *,
        sheet_name: str | None = None,
    ) -> DistributionChartResult:
        """Render a histogram (frequency + cumulative-% overlay, P10-P90
        band) of `output_name`'s simulation samples as a new sheet.

        Reads the per-iteration sample array from the active `.vmrs` via
        `get_samples`, bins it onto round boundaries, and writes the
        native Excel chart via `DistributionChartWriter`. Idempotent — a
        target sheet of the same name is replaced. This is the
        Results-Viewer histogram, persisted into the workbook."""
        return self._create_distribution_chart(
            output_name, workbook, chart_kind="histogram", sheet_name=sheet_name,
        )

    def create_cdf_chart(
        self,
        output_name: str,
        workbook: str | None = None,
        *,
        sheet_name: str | None = None,
    ) -> DistributionChartResult:
        """Render the ascending cumulative-probability curve (CDF) of
        `output_name`'s simulation samples as a new sheet.

        Same machinery as `create_histogram_chart` but draws the
        cumulative line on its own (the "chance the output is below X"
        view). Idempotent — a target sheet of the same name is
        replaced."""
        return self._create_distribution_chart(
            output_name, workbook, chart_kind="cdf", sheet_name=sheet_name,
        )

    def _create_distribution_chart(
        self,
        output_name: str,
        workbook: str | None,
        *,
        chart_kind: str,
        sheet_name: str | None,
    ) -> DistributionChartResult:
        samples = self.get_samples(output_name, workbook)
        wb_name = workbook or self._excel.get_active_workbook().name
        # The chart writer needs the raw xlwings book handle.
        if not self._excel.is_connected():
            self._excel.connect()
        app = self._excel._app  # bridge-internal access
        assert app is not None  # connect() guarantees this
        book = app.books[wb_name]
        return DistributionChartWriter.write(
            book, output_name, samples,
            chart_kind=chart_kind, sheet_name=sheet_name,
        )

    def run_scenarios(
        self,
        sheet: str,
        cell: str,
        values: list[float],
        *,
        workbook: str | None = None,
        samples: int = 1000,
        seed: int = 1,
    ) -> ScenarioSweepResult:
        """Sweep a fixed input across `values`, running a full simulation
        per value. Returns aggregate stats per output per scenario.

        Workflow:
        1. Capture the cell's current formula (so we can restore it).
        2. For each value: write the literal, run a sim, pull P5/P50/P95
           + mean for every output.
        3. Restore the original formula — even if a scenario raises.

        The cell ends up holding its original content after the sweep
        regardless of outcome, so this is safe to interrupt."""
        wb_name = workbook or self._excel.get_active_workbook().name
        original = self._excel.get_cell(wb_name, sheet, cell)
        original_formula = original.formula or ""
        # If the cell holds a raw number (no formula), restoring means
        # writing the literal back; serialize via Excel's expected form.
        if not original_formula and original.value is not None:
            original_formula = f"={original.value}"

        result = ScenarioSweepResult(
            workbook_name=wb_name,
            sheet=sheet,
            cell=cell,
            original_formula=original_formula,
            samples_per_scenario=samples,
        )
        try:
            for value in values:
                # Write the override (literal value, no formula prefix).
                self._excel.write_cell(wb_name, sheet, cell, str(value))
                # Run the sim — produces .vmrs and auto-pins it.
                self.run_simulation(
                    workbook=wb_name, samples=samples, seed=seed,
                )
                # Read every output's stats from the just-produced .vmrs
                # (or, without MRService.dll, from the live session).
                output_names = [o.name for o in self.list_outputs(wb_name)]
                stats_list = self.get_simulation_results(
                    wb_name, output_names,
                    percentiles=(0.05, 0.50, 0.95),
                )
                outcomes = [
                    ScenarioOutcome(
                        output_name=s.output_name,
                        mean=s.mean,
                        p5=s.percentiles.get(0.05, s.min),
                        p50=s.percentiles.get(0.50, s.mean),
                        p95=s.percentiles.get(0.95, s.max),
                    )
                    for s in stats_list
                ]
                result.scenarios.append(
                    ScenarioRun(scenario_value=value, outputs=outcomes)
                )
        finally:
            # Restore — even on exception. This is non-negotiable; an
            # interrupted sweep that left the cell at a random scenario
            # value would be a nightmare for the user.
            if original_formula:
                try:
                    self._excel.write_cell(
                        wb_name, sheet, cell, original_formula
                    )
                except Exception:
                    pass
        return result

    def list_vmrs_variables(
        self,
        workbook: str | None = None,
    ) -> list[dict[str, str | int]]:
        """Enumerate VoseInput / VoseOutput names from the workbook
        that also have data in the active `.vmrs`. Each entry includes
        name, kind ('input' / 'output'), variable ID, and iteration count."""
        wb_path, _ = self._resolve_workbook_and_outputs(workbook, None)
        wb = workbook or self._excel.get_active_workbook().name
        candidates: list[tuple[str, str]] = []
        for o in self.list_outputs(wb):
            candidates.append((o.name, "output"))
        for i in self.list_inputs(wb):
            candidates.append((i.name, "input"))
        try:
            entries = self._results.list_variables(wb_path, candidates)
        except ModelRiskNotLoadedError as dll_exc:
            kind_by_name = dict(reversed(candidates))
            samples_map = self._insession_samples(
                workbook, [n for n, _ in candidates], dll_exc,
                include_inputs=True,
            )
            return [
                {
                    "name": name,
                    "var_id": -1,
                    "kind": kind_by_name.get(name, "unknown"),
                    "iterations": len(samples),
                    "source": "in-session",
                }
                for name, samples in samples_map.items()
            ]
        return [e.to_dict() for e in entries]

    def get_samples(
        self,
        output_name: str,
        workbook: str | None = None,
        *,
        max_n: int = 10_000,
    ) -> list[float]:
        """Raw per-iteration sample array for one variable."""
        wb_path, _ = self._resolve_workbook_and_outputs(workbook, None)
        try:
            samples = self._results.get_samples(
                output_name, wb_path, max_n=max_n
            )
        except ModelRiskNotLoadedError as dll_exc:
            samples_map = self._insession_samples(
                workbook, [output_name], dll_exc,
                include_inputs=True, max_n=max_n,
            )
            if output_name not in samples_map:
                raise SimulationFailedError(
                    f"Variable {output_name!r} has no in-session samples. "
                    "Call list_vmrs_variables to see what's available."
                ) from dll_exc
            samples = samples_map[output_name]
        return list(samples)

    def get_sensitivity_ranking(
        self,
        output_name: str,
        workbook: str | None = None,
    ) -> SensitivityRanking:
        wb_path, _ = self._resolve_workbook_and_outputs(workbook, None)
        wb = workbook or self._excel.get_active_workbook().name
        input_names = [i.name for i in self.list_inputs(wb)]
        try:
            return self._results.get_sensitivity_ranking(
                output_name, input_names, wb_path
            )
        except ModelRiskNotLoadedError as dll_exc:
            samples_map = self._insession_samples(
                wb, [output_name, *input_names], dll_exc,
                include_inputs=True,
            )
            if output_name not in samples_map:
                raise SimulationFailedError(
                    f"Output {output_name!r} has no in-session samples — "
                    "cannot build a sensitivity ranking."
                ) from dll_exc
            out_samples = samples_map.pop(output_name)
            wanted = set(input_names)
            return sensitivity_from_samples(
                output_name,
                out_samples,
                [(n, s) for n, s in samples_map.items() if n in wanted],
            )

    # ------------------------------------------------------------------
    # In-session fallback plumbing (no MRService.dll — see
    # bridge/insession.py for the verified VoseSimValue semantics)
    # ------------------------------------------------------------------

    def _insession_samples(
        self,
        workbook: str | None,
        names: list[str],
        dll_error: ModelRiskNotLoadedError,
        *,
        include_inputs: bool = False,
        max_n: int = 100_000,
    ) -> dict[str, tuple[float, ...]]:
        """Resolve `names` to their VoseOutput / VoseInput wrapper cells
        and extract per-iteration samples from the live session. Raises
        SimulationFailedError (chained to the DLL error) when nothing
        can be read."""
        wb_name = workbook or self._excel.get_active_workbook().name
        wanted = set(names)
        targets: list[tuple[str, str, str]] = []
        seen: set[str] = set()
        scans: list[list[ModelRiskOutput] | list[ModelRiskInput]] = [
            self.list_outputs(wb_name)
        ]
        if include_inputs:
            scans.append(self.list_inputs(wb_name))
        for scan in scans:
            for item in scan:
                if item.name in wanted and item.name not in seen:
                    targets.append(
                        (item.name, item.ref.sheet, item.ref.cell)
                    )
                    seen.add(item.name)
        if not targets:
            raise SimulationFailedError(
                f"MRService.dll is unavailable ({dll_error}) and none of "
                f"{names!r} match a VoseOutput/VoseInput cell in "
                f"{wb_name!r}, so the in-session fallback has nothing to "
                "read. Update ModelRisk from vosesoftware.com to get "
                "MRService.dll, or check the variable names."
            ) from dll_error
        result = self._insession.read_many(
            wb_name, targets,
            max_n=max_n, n_hint=self._last_sim_iterations,
        )
        return result

    def _resolve_workbook_and_outputs(
        self,
        workbook: str | None,
        names: list[str] | None,
        *,
        include_inputs: bool = False,
    ) -> tuple[str | None, list[str]]:
        wb_name = workbook or self._excel.get_active_workbook().name
        try:
            books = self._excel.list_workbooks()
            wb_info = next((b for b in books if b.name == wb_name), None)
            wb_path = wb_info.path if wb_info else None
        except Exception:
            wb_path = None
        resolved: list[str] = list(names) if names else []
        if not resolved:
            resolved = [o.name for o in self.list_outputs(wb_name)]
            if include_inputs:
                resolved += [i.name for i in self.list_inputs(wb_name)]
        return wb_path, resolved

    # ------------------------------------------------------------------
    # Building-tool support — every write goes through here (spec §11)
    # ------------------------------------------------------------------

    def safe_write_cell(
        self,
        ref: CellRef,
        new_formula: str,
        *,
        allow_overwrite_non_vose: bool = False,
    ) -> InsertResult:
        with self._writer_mutex.held(timeout_ms=0):
            existing = self._excel.get_cell(ref.workbook, ref.sheet, ref.cell)
            previous_formula = existing.formula or ""
            previous_value = existing.value
            if (
                previous_formula
                and not allow_overwrite_non_vose
                and not is_vose_formula(previous_formula, self._catalogue)
            ):
                raise CellReferenceError(
                    f"Refusing to overwrite cell {ref.a1!r}: it contains a "
                    f"non-Vose formula ({previous_formula!r}). Use a tool "
                    f"that explicitly replaces (e.g. "
                    f"replace_constant_with_distribution), or pass a "
                    f"cell that's empty or already contains a Vose formula."
                )
            self._excel.write_cell(ref.workbook, ref.sheet, ref.cell, new_formula)
            append_write_log(
                cell=f"{ref.workbook}!{ref.sheet}!{ref.cell}",
                before_formula=previous_formula,
                before_value=previous_value,
                after_formula=new_formula,
                log_path=self._settings.writes_log_path,
            )
        return InsertResult(
            cell=ref,
            formula=new_formula,
            written=True,
            previous_formula=previous_formula or None,
        )

    def safe_write_array_formula(
        self,
        workbook: str,
        sheet: str,
        range_ref: str,
        formula: str,
        *,
        allow_overwrite_non_vose: bool = False,
    ) -> InsertResult:
        """Array-enter (CSE) `formula` across `range_ref`, with the same
        safety rails as `safe_write_cell`: writer mutex, refuse-to-
        overwrite guard (checked on every cell of the block), and an
        audit-log record per cell so `restore_cell` can roll back each
        one. Required for array-returning Vose functions (copulas,
        VoseTime* series) — a single-cell write leaves the rest of the
        block empty and downstream references silently degrade."""
        with self._writer_mutex.held(timeout_ms=0):
            info = self._excel.read_range(workbook, sheet, range_ref)
            anchor_ref = CellRef(
                workbook=workbook, sheet=sheet,
                cell=range_ref.split(":")[0].replace("$", ""),
            )
            for row in info.formulas:
                for prev in row:
                    if (
                        prev
                        and not allow_overwrite_non_vose
                        and not is_vose_formula(prev, self._catalogue)
                    ):
                        raise CellReferenceError(
                            f"Refusing to array-write over {workbook}!"
                            f"{sheet}!{range_ref}: a cell in the block "
                            f"contains a non-Vose formula ({prev!r}). "
                            f"Clear the block or pick an empty range."
                        )
            self._excel.write_array_formula(workbook, sheet, range_ref, formula)
            # One audit record per cell so per-cell restore still works.
            for r_i, row in enumerate(info.formulas):
                for c_i, prev in enumerate(row):
                    cell_a1 = _offset_a1(anchor_ref.cell, r_i, c_i)
                    append_write_log(
                        cell=f"{workbook}!{sheet}!{cell_a1}",
                        before_formula=prev or "",
                        before_value=None,
                        after_formula=f"{{={formula.lstrip('=')}}}",
                        log_path=self._settings.writes_log_path,
                    )
        return InsertResult(
            cell=anchor_ref,
            formula=formula if formula.startswith("=") else "=" + formula,
            written=True,
            previous_formula=None,
        )

    def restore_cell(
        self,
        ref: CellRef,
        *,
        since: datetime | None = None,
    ) -> InsertResult:
        records = _read_audit_log(self._settings.writes_log_path)
        target = f"{ref.workbook}!{ref.sheet}!{ref.cell}"
        matches = [
            r for r in records
            if r.get("cell") == target
            and (since is None or _parse_ts(r.get("ts", "")) >= since)
        ]
        if not matches:
            raise CellReferenceError(
                f"No audit-log entry found for {ref.a1!r}"
                + (f" since {since.isoformat()}" if since else "")
                + "."
            )
        matches.sort(key=lambda r: r.get("ts", ""))
        pre_formula = matches[0].get("before_formula") or ""
        with self._writer_mutex.held(timeout_ms=0):
            current = self._excel.get_cell(ref.workbook, ref.sheet, ref.cell)
            self._excel.write_cell(
                ref.workbook, ref.sheet, ref.cell, pre_formula
            )
            append_write_log(
                cell=f"{ref.workbook}!{ref.sheet}!{ref.cell}",
                before_formula=current.formula or "",
                before_value=current.value,
                after_formula=pre_formula,
                log_path=self._settings.writes_log_path,
            )
        return InsertResult(
            cell=ref,
            formula=pre_formula,
            written=True,
            previous_formula=current.formula or None,
        )

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _first_distribution_head(self, formula: str) -> str | None:
        for head in extract_call_heads(formula):
            spec = self._catalogue.get(head)
            if spec is None:
                continue
            if spec.category in _DISTRIBUTION_CATEGORIES:
                return head
        return None

    @staticmethod
    def _extract_top_level_args(formula: str, function_name: str) -> list[str]:
        idx = formula.find(function_name + "(")
        if idx < 0:
            return []
        i = idx + len(function_name) + 1
        depth = 1
        in_string = False
        args: list[str] = []
        buf: list[str] = []
        while i < len(formula) and depth > 0:
            ch = formula[i]
            if ch == '"':
                if in_string and i + 1 < len(formula) and formula[i + 1] == '"':
                    buf.append('""')
                    i += 2
                    continue
                in_string = not in_string
                buf.append(ch)
                i += 1
                continue
            if not in_string:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        break
                elif ch == "," and depth == 1:
                    args.append("".join(buf).strip())
                    buf = []
                    i += 1
                    continue
            buf.append(ch)
            i += 1
        if buf:
            args.append("".join(buf).strip())
        return args


def _joined(*notes: str | None) -> str | None:
    return " ".join(n for n in notes if n) or None


def _is_live_formula(formula: str | None) -> bool:
    """True only for a REAL formula (starts with '='). xlwings returns a
    text cell's content through `.formula` unchanged, so instructional
    text like 'wrap as VoseOutput("NPV")' previously registered as a
    live output — phantom entries in list_outputs / list_distributions /
    plan_risk_model, duplicate rows in executive summaries, and noise in
    audits (the demo-gallery live test surfaced all of these). Same rule
    get_workbook_summary already applied for bug #27, now centralised."""
    if not formula:
        return False
    return formula.lstrip().startswith("=")


def _offset_a1(anchor: str, d_rows: int, d_cols: int) -> str:
    """Offset an A1 reference by (rows, cols) — for per-cell audit-log
    records of an array-formula block."""
    m = re.match(r"^\$?([A-Za-z]{1,3})\$?(\d+)$", anchor.strip())
    if not m:
        return anchor
    col_num = 0
    for ch in m.group(1).upper():
        col_num = col_num * 26 + (ord(ch) - 64)
    col_num += d_cols
    row = int(m.group(2)) + d_rows
    col = ""
    while col_num > 0:
        col_num, rem = divmod(col_num - 1, 26)
        col = chr(65 + rem) + col
    return f"{col}{row}"


def _unescape_excel_string(raw: str) -> str:
    return raw.replace('""', '"')


def _coerce_displayable(value: Any) -> float | str | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        return float(value)
    return str(value)


def _read_audit_log(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    records: list[dict[str, Any]] = []
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            records.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return records


def _parse_ts(ts: str) -> datetime:
    try:
        return datetime.fromisoformat(ts)
    except (TypeError, ValueError):
        return datetime.min


__all__ = ["ModelRiskBridge"]
