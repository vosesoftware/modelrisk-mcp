"""Tests for auto-launching ModelRisk when no Excel is running.

The bridge starts ModelRisk through its own launcher, and without one it
starts an attachable Excel via ``xw.App(add_book=True)`` and registers the
ModelRisk XLL into it (rather than erroring or relying on the user to open
Excel first). The launcher brings Excel up on the start screen with no
workbook, which xlwings does not see, so the bridge adds one. These tests
drive the launch + attach loop with a fake xlwings whose ``apps.active``
flips from None to an app once Excel is started."""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

from modelrisk_mcp.bridge import excel
from modelrisk_mcp.bridge.excel import ExcelBridge
from modelrisk_mcp.errors import ExcelNotRunningError


class _FakeApps:
    def __init__(self, active: Any) -> None:
        self.active = active
        self.count = 1 if active is not None else 0


class _FakeXlwings:
    """Stand-in for the xlwings module. `apps.active` starts None; once
    `App(add_book=True)` is called it 'starts Excel' and apps.active
    becomes a fake app (an attachable Excel with a blank book)."""

    def __init__(self, *, app_raises: bool = False) -> None:
        self._app = object()
        self.apps = _FakeApps(None)
        self._app_raises = app_raises
        self.app_calls: list[dict[str, Any]] = []

    def App(self, **kwargs: Any) -> Any:  # noqa: N802 — mirrors xw.App
        self.app_calls.append(kwargs)
        if self._app_raises:
            raise RuntimeError("Excel failed to start")
        self.apps = _FakeApps(self._app)
        return self._app

    def go_live(self) -> None:
        self.apps = _FakeApps(self._app)


def _bridge(xw: _FakeXlwings, *, auto_launch: bool) -> ExcelBridge:
    b = ExcelBridge(auto_launch=auto_launch)
    b._xlwings = xw  # type: ignore[assignment]
    # The add-in-loading calls touch COM; stub them to no-ops for unit
    # tests (live XLL registration is exercised against real Excel).
    b.register_modelrisk_xlls = lambda: []  # type: ignore[method-assign]
    b.find_modelrisk_xll_paths = lambda: []  # type: ignore[method-assign]
    return b


@pytest.fixture(autouse=True)
def _no_real_launcher(monkeypatch: pytest.MonkeyPatch) -> None:
    """These tests must not start the ModelRisk of the PC they run on."""
    monkeypatch.setattr(excel, "_modelrisk_launcher", lambda: None)
    monkeypatch.setattr(excel, "_excel_without_workbook", lambda: None)


class TestThroughTheLauncher:
    """ModelRisk's own launcher comes first: with "Start with Excel" off, ModelRisk works in no other new Excel."""

    def _starts(
        self, monkeypatch: pytest.MonkeyPatch, xw: _FakeXlwings, *, seen_after: float = 0.0
    ) -> list[str]:
        """What was done, in order; xlwings sees the Excel `seen_after` seconds after it got its workbook."""
        did: list[str] = []
        clock = [0.0]

        def sleep(seconds: float) -> None:
            clock[0] += seconds
            if "workbook" in did and clock[0] >= seen_after:
                xw.go_live()

        monkeypatch.setattr(excel.time, "monotonic", lambda: clock[0])
        monkeypatch.setattr(excel.time, "sleep", sleep)

        def add() -> None:
            did.append("workbook")
            sleep(0)

        books = SimpleNamespace(Count=0, Add=add)
        monkeypatch.setattr(excel, "_modelrisk_launcher", lambda: Path("C:/ModelRisk.exe"))
        monkeypatch.setattr(
            excel, "_excel_without_workbook", lambda: SimpleNamespace(Workbooks=books) if did else None
        )
        monkeypatch.setattr(excel.subprocess, "Popen", lambda *a, **k: did.append("launcher"))
        return did

    @pytest.mark.parametrize("seen_after", [0.0, 2.0])
    def test_any_tool_gets_the_launchers_excel(self, seen_after: float, monkeypatch: pytest.MonkeyPatch) -> None:
        xw = _FakeXlwings()
        b = _bridge(xw, auto_launch=True)
        did = self._starts(monkeypatch, xw, seen_after=seen_after)
        b.connect()
        assert did == ["launcher", "workbook"]
        assert b._app is xw.apps.active
        assert xw.app_calls == []  # no second Excel

    def test_an_excel_that_cannot_be_attached_is_started_as_before(self, monkeypatch: pytest.MonkeyPatch) -> None:
        xw = _FakeXlwings()
        b = _bridge(xw, auto_launch=True)
        did = self._starts(monkeypatch, xw, seen_after=60)
        b.connect()
        assert did == ["launcher", "workbook"]
        assert len(xw.app_calls) == 1

    def test_nothing_is_started_when_auto_launch_is_off(self, monkeypatch: pytest.MonkeyPatch) -> None:
        xw = _FakeXlwings()
        b = _bridge(xw, auto_launch=False)
        did = self._starts(monkeypatch, xw)
        with pytest.raises(ExcelNotRunningError):
            b.connect()
        assert did == []


class TestLaunchModelrisk:
    def test_starts_attachable_excel(self) -> None:
        xw = _FakeXlwings()
        b = _bridge(xw, auto_launch=True)
        assert b.launch_modelrisk() is True
        # Started Excel WITH a blank workbook so it's COM-attachable.
        assert xw.app_calls and xw.app_calls[0].get("add_book") is True
        assert b._app is not None

    def test_returns_false_when_excel_fails_to_start(self) -> None:
        xw = _FakeXlwings(app_raises=True)
        b = _bridge(xw, auto_launch=True)
        assert b.launch_modelrisk() is False

    def test_loads_addin_after_start(self) -> None:
        xw = _FakeXlwings()
        b = _bridge(xw, auto_launch=True)
        registered: list[str] = []
        b.register_modelrisk_xlls = lambda: []  # type: ignore[method-assign]
        b.find_modelrisk_xll_paths = (  # type: ignore[method-assign]
            lambda: [r"C:\Program Files\Vose Software\ModelRisk\ModelRisk.xll"]
        )
        b.register_xll = lambda p: registered.append(p) or True  # type: ignore[method-assign]
        assert b.launch_modelrisk() is True
        assert registered == [
            r"C:\Program Files\Vose Software\ModelRisk\ModelRisk.xll"
        ]


class _AddIns:
    """Excel's list of add-ins, 1-based as COM's."""

    def __init__(self, *files: str) -> None:
        self._all = [SimpleNamespace(Name=Path(f).name, FullName=f, Installed=True) for f in files]
        self.Count = len(self._all)

    def __call__(self, i: int) -> Any:
        return self._all[i - 1]


class TestAnAddInWithoutTheFunctions:
    """An add-in with "ModelRisk" in its name but no Vose functions. Its name sorts before ModelRisk.xll,
    and the server took it for ModelRisk: Excel then had a ribbon and no Vose functions."""

    ENGINE = r"C:\Program Files\Vose Software\ModelRisk\ModelRisk.xll"
    OTHER = r"C:\Program Files\Vose Software\ModelRisk\ModelRisk-UI-Test.xll"

    def test_it_is_not_found_on_disk_as_modelrisk(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        folder = tmp_path / "Vose Software" / "ModelRisk"
        folder.mkdir(parents=True)
        for file in (self.ENGINE, self.OTHER):
            (folder / Path(file).name).touch()
        for env in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):
            monkeypatch.setenv(env, str(tmp_path))
        assert ExcelBridge(auto_launch=False).find_modelrisk_xll_paths() == [str(folder / "ModelRisk.xll")]

    def test_it_is_not_registered_again(self) -> None:
        b = ExcelBridge(auto_launch=False)
        b._app = SimpleNamespace(api=SimpleNamespace(AddIns=_AddIns(self.OTHER, self.ENGINE)))  # type: ignore[assignment]
        b._ensure = lambda: b._app  # type: ignore[method-assign]
        registered: list[str] = []
        b.register_xll = lambda p: registered.append(p) or True  # type: ignore[method-assign]
        assert b.register_modelrisk_xlls() == ["ModelRisk.xll"]
        assert registered == [self.ENGINE]


class TestConnectAutoLaunch:
    def test_connect_auto_launches_when_no_excel(self, monkeypatch) -> None:
        xw = _FakeXlwings()
        b = _bridge(xw, auto_launch=True)
        called = {"n": 0}

        def _fake_launch(*, timeout_s: float = 45.0) -> bool:
            called["n"] += 1
            xw.go_live()
            b._app = xw.apps.active
            return True

        monkeypatch.setattr(b, "launch_modelrisk", _fake_launch)
        b.connect()
        assert called["n"] == 1
        assert b._app is not None

    def test_connect_raises_when_autolaunch_disabled(self) -> None:
        xw = _FakeXlwings()  # no Excel
        b = _bridge(xw, auto_launch=False)
        with pytest.raises(ExcelNotRunningError) as ei:
            b.connect()
        assert "auto-launch is disabled" in str(ei.value)

    def test_connect_attaches_without_launching_when_excel_present(
        self, monkeypatch
    ) -> None:
        xw = _FakeXlwings()
        xw.go_live()  # Excel already running
        b = _bridge(xw, auto_launch=True)
        launched = {"n": 0}
        monkeypatch.setattr(
            b, "launch_modelrisk",
            lambda **kw: launched.__setitem__("n", launched["n"] + 1) or True,
        )
        b.connect()
        assert launched["n"] == 0  # never needed to launch
        assert b._app is not None


class TestEnvToggle:
    def test_env_disables_auto_launch(self, monkeypatch) -> None:
        monkeypatch.setenv("MODELRISK_AUTO_LAUNCH", "0")
        assert ExcelBridge()._auto_launch is False

    def test_env_default_on(self, monkeypatch) -> None:
        monkeypatch.delenv("MODELRISK_AUTO_LAUNCH", raising=False)
        assert ExcelBridge()._auto_launch is True


class _Windows:
    """The windows of one Excel (process 7), topmost first, and which of their grids answers."""

    def __init__(self, monkeypatch: pytest.MonkeyPatch, answers: dict[int, bool]) -> None:
        win32gui = pytest.importorskip("win32gui")
        win32process = pytest.importorskip("win32process")
        from xlwings import _xlwindows

        def each(call: Any, extra: Any) -> None:
            for hwnd in answers:
                call(hwnd, extra)

        monkeypatch.setattr(win32gui, "EnumWindows", each)
        monkeypatch.setattr(win32gui, "GetClassName", lambda hwnd: "XLMAIN")
        monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda hwnd: (1, 7 if hwnd < 100 else 8))
        monkeypatch.setattr(_xlwindows, "is_hwnd_xl_app", lambda hwnd: answers[hwnd])


def _app_on(hwnd: int) -> Any:
    return SimpleNamespace(impl=SimpleNamespace(_hwnd=hwnd, _xl=None))


def test_the_hidden_window_of_the_start_screen_is_passed_over(monkeypatch: pytest.MonkeyPatch) -> None:
    """Excel opened behind the chat: its start screen's window, hidden by now, is still above the
    workbook's, and refused wizard_open with "Unspecified error" (25 December 2026). Window 101
    belongs to another Excel."""
    _Windows(monkeypatch, {10: False, 101: True, 11: True})
    xw = _FakeXlwings()
    xw.apps = _FakeApps(_app_on(10))
    assert _bridge(xw, auto_launch=False)._attach_active().impl._hwnd == 11


def test_a_window_that_answers_is_kept(monkeypatch: pytest.MonkeyPatch) -> None:
    _Windows(monkeypatch, {10: True, 11: True})
    xw = _FakeXlwings()
    xw.apps = _FakeApps(_app_on(10))
    assert _bridge(xw, auto_launch=False)._attach_active().impl._hwnd == 10


def test_an_excel_of_which_no_window_answers_stays_as_it_was(monkeypatch: pytest.MonkeyPatch) -> None:
    _Windows(monkeypatch, {10: False, 11: False})
    xw = _FakeXlwings()
    xw.apps = _FakeApps(_app_on(10))
    assert _bridge(xw, auto_launch=False)._attach_active().impl._hwnd == 10


def test_xlwings_does_not_close_other_excels_when_the_server_ends(monkeypatch: pytest.MonkeyPatch) -> None:
    """xlwings registers a clean-up that kills every Excel without a workbook window it can see."""
    _xlwindows = pytest.importorskip("xlwings._xlwindows")
    taken_out: list[Any] = []
    monkeypatch.setattr(excel.atexit, "unregister", taken_out.append)
    ExcelBridge(auto_launch=False)._load_xlwings()
    assert _xlwindows.cleanup in taken_out
