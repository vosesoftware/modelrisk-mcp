"""The seven wizard tools, against a stand-in for ModelRisk Wizards' helper program.

The stand-in is started as a program of its own, as the real one is, so these tests cover the
pipes, the encoding and the time limit too."""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

import pytest

from modelrisk_mcp import __main__ as cli
from modelrisk_mcp import config, wizards_helper
from modelrisk_mcp.tools import wizards

SEVEN = {
    "wizard_list", "wizard_start", "wizard_next", "wizard_add_source",
    "wizard_put", "wizard_review", "wizard_open",
}

WIZARD_PROMPTS = {"calculate-a-risk", "poschitat-risk", "fill-in-a-wizard"}

FAKE = r'''
import json, os, sys, time
asked = json.loads(sys.stdin.buffer.read().decode("utf-8"))
here = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(here, "log.jsonl"), "a", encoding="utf-8") as f:
    f.write(json.dumps(asked, ensure_ascii=False) + "\n")
name, args = asked["request"], asked["arguments"]
def say(ok, **rest):
    sys.stdout.buffer.write((json.dumps({"ok": ok, "contractVersion": 1, "request": name, **rest}, ensure_ascii=False) + "\n").encode("utf-8"))
    sys.exit(0)
if args.get("case") == "slow": time.sleep(30)
if args.get("case") == "broken": print("not json"); sys.exit(3)
if args.get("case") == "refused": say(False, error={"code": "CASE_NOT_FOUND", "message": "Файла нет."})
if name == "describe":
    say(True, result={"tools": [{"name": n, "title": "T " + n, "description": "Helper's text for " + n,
        "inputSchema": {"type": "object", "properties": {"only": {"type": "string"}}}} for n in SEVEN],
        "prompt": {"name": "fill-in-a-wizard", "text": "The helper's prompt."}})
if name == "wizard_open":
    shown = {"windowOpen": args["case"] == "shown"} if args["case"] != "older" else {}
    full = "C:\\Users\\Ann\\Cases\\" + args["case"] if args["case"].endswith(".json") else args["case"]
    say(True, result={"case": args["case"], "command": "MRS_OpenCyberWizard", "arguments": [full, "en"],
        "whenOpened": "It is open.", "whenNotOpened": "Open it by hand.", **shown})
say(True, result={"echo": args})
'''.replace("SEVEN", repr(sorted(SEVEN)))


@pytest.fixture
def fake(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """A helper in a folder of its own, found through the environment variable."""
    script = tmp_path / "fake.py"
    script.write_text(FAKE, encoding="utf-8")
    if sys.platform == "win32":
        program = tmp_path / "fake.cmd"
        program.write_text(f'@"{sys.executable}" "{script}"\n', encoding="utf-8")
    else:
        program = tmp_path / "fake.sh"
        program.write_text(f'#!/bin/sh\nexec "{sys.executable}" "{script}"\n', encoding="utf-8")
        program.chmod(0o755)
    monkeypatch.setenv(wizards_helper.HELPER_VARIABLE, str(program))
    wizards_helper.forget_texts()
    yield tmp_path
    wizards_helper.forget_texts()


def _log(folder: Path) -> list[dict[str, Any]]:
    return [json.loads(line) for line in (folder / "log.jsonl").read_text(encoding="utf-8").splitlines()]


class TestCalls:
    def test_a_call_goes_through_with_only_what_was_given(self, fake: Path) -> None:
        assert wizards.wizard_start(wizard="cyber", name="Фирма «Ромашка»") == {"echo": {"wizard": "cyber", "name": "Фирма «Ромашка»"}}
        # which wizard is never guessed: the helper says which there are
        assert wizards.wizard_start(file="C:/x.portfolio.json") == {"echo": {"file": "C:/x.portfolio.json"}}
        assert wizards.wizard_list(search="как удержание меняет результат") == {"echo": {"search": "как удержание меняет результат"}}
        assert _log(fake) == [
            {"contractVersion": 1, "request": "wizard_start", "arguments": {"wizard": "cyber", "name": "Фирма «Ромашка»"}},
            {"contractVersion": 1, "request": "wizard_start", "arguments": {"file": "C:/x.portfolio.json"}},
            {"contractVersion": 1, "request": "wizard_list", "arguments": {"search": "как удержание меняет результат"}},
        ]

    def test_values_keep_the_contracts_names_and_unknown_ones_go_through(self, fake: Path) -> None:
        values = [
            wizards.WizardValue.model_validate({"input": "client.revenue", "value": 1.2, "startingPoint": True}),
            wizards.WizardValue.model_validate({"input": "client.name", "page": 3}),
            wizards.WizardValue.model_validate({"input": "segments[S2].premium", "value": "1 500", "others": [{"value": "1 650", "source": "Q2"}]}),
        ]
        items = [
            wizards.WizardItem.model_validate({"list": "services", "name": "Shop", "steps": False}),
            wizards.WizardItem.model_validate({"action": "import", "list": "losses", "import": {"file": "Убытки.xlsx", "columns": {"date": "Дата"}}}),
        ]
        sent = wizards.wizard_put(case="c", values=values, items=items)["echo"]
        assert sent == {
            "case": "c",
            "values": [
                {"input": "client.revenue", "value": 1.2, "startingPoint": True},
                {"input": "client.name", "page": 3},
                {"input": "segments[S2].premium", "value": "1 500", "others": [{"value": "1 650", "source": "Q2"}]},
            ],
            "items": [
                {"list": "services", "name": "Shop", "steps": False},
                {"action": "import", "list": "losses", "import": {"file": "Убытки.xlsx", "columns": {"date": "Дата"}}},
            ],
        }

    def test_a_refusal_reaches_the_client_in_the_helpers_words(self, fake: Path) -> None:
        with pytest.raises(wizards_helper.WizardsHelperError, match=r"Файла нет\. \[CASE_NOT_FOUND\]") as refused:
            wizards.wizard_next(case="refused")
        assert refused.value.code == "CASE_NOT_FOUND"

    def test_no_valid_answer_is_an_error_not_a_crash(self, fake: Path) -> None:
        with pytest.raises(wizards_helper.WizardsHelperError, match="exit code 3"):
            wizards.wizard_next(case="broken")

    def test_a_helper_that_hangs_is_given_up(self, fake: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        # the stand-in is a program that starts another one, as the real helper does:
        # both end, and nobody waits for the second one's 30 seconds
        started = time.monotonic()
        with pytest.raises(wizards_helper.WizardsHelperError, match="TIMEOUT"):
            wizards_helper.call("wizard_next", {"case": "slow"}, timeout=2)
        assert time.monotonic() - started < 15

    def test_without_the_helper_each_call_says_what_to_install(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv(wizards_helper.HELPER_VARIABLE, str(tmp_path / "missing.exe"))
        with pytest.raises(wizards_helper.WizardsNotInstalledError, match="ModelRisk Wizards"):
            wizards.wizard_list()
        assert wizards_helper.texts() is None


@pytest.mark.skipif(sys.platform != "win32", reason="the Windows registry")
class TestFinding:
    @pytest.mark.parametrize(("keys", "found"), [
        ({r"Software\Vose Software\ModelRisk Wizards": {"Assistant": r"C:\V\Wizards.Assistant.exe"}}, ["V"]),
        # another vendor's edition is found by the product's name; Vose Software's own comes first
        ({r"Software\Another\ModelRisk Wizards": {"Assistant": r"C:\A\Wizards.Assistant.exe"},
          r"Software\Another\Something": {"Assistant": r"C:\S\Wizards.Assistant.exe"},
          r"Software\Vose Software\ModelRisk Wizards": {"Assistant": r"C:\V\Wizards.Assistant.exe"}}, ["V", "A"]),
        # nothing registered: beside the add-in that Excel loads
        ({r"Software\Microsoft\Office\16.0\Excel\Options": {"OPEN": r'/R "C:\E\Wizards.xll"', "Font": "x"}}, ["E"]),
        ({r"Software\Vose Software\ModelRisk Wizards": {"Other": "x"}}, []),
    ])
    def test_the_helper_is_found_under_any_vendor_or_beside_excels_add_in(
        self, keys: dict[str, dict[str, str]], found: list[str], monkeypatch: pytest.MonkeyPatch
    ) -> None:
        import winreg

        class Key:
            def __init__(self, path: str) -> None:
                self.path = path

            def __enter__(self) -> Key:
                return self

            def __exit__(self, *a: object) -> None:
                pass

        def opened(root: int, path: str) -> Key:
            if path != "Software" and path not in keys:
                raise FileNotFoundError(path)
            return Key(path)

        vendors = list(dict.fromkeys(k.split("\\")[1] for k in keys))
        monkeypatch.setattr(winreg, "OpenKey", opened)
        monkeypatch.setattr(winreg, "EnumKey", lambda key, i: vendors[i])
        monkeypatch.setattr(winreg, "QueryInfoKey", lambda key: (len(vendors), len(keys.get(key.path, {})), 0))
        monkeypatch.setattr(winreg, "EnumValue", lambda key, i: (*list(keys[key.path].items())[i], 1))

        def value(key: Key, name: str) -> tuple[str, int]:
            if name not in keys[key.path]:
                raise FileNotFoundError(name)
            return keys[key.path][name], 1

        monkeypatch.setattr(winreg, "QueryValueEx", value)
        assert [str(p) for p in wizards_helper._registered()] == [rf"C:\{f}\Wizards.Assistant.exe" for f in found]


class TestOpening:
    def test_the_wizard_opens_in_excel(self, fake: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        ran: list[tuple[str, list[str]]] = []
        monkeypatch.setattr(wizards, "_open_in_excel", lambda c, a: ran.append((c, a)))
        assert wizards.wizard_open(case="x") == {"case": "x", "opened": True, "then": "It is open."}
        assert ran == [("MRS_OpenCyberWizard", ["x", "en"])]

    def test_a_window_that_shows_the_case_already_needs_no_excel(
        self, fake: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        ran: list[str] = []
        monkeypatch.setattr(wizards, "_open_in_excel", lambda c, a: ran.append(a[0]))
        assert wizards.wizard_open(case="shown") == {"case": "shown", "opened": True, "then": "It is open."}
        assert ran == []
        # a helper from before the live window says nothing about it
        assert wizards.wizard_open(case="older") == {"case": "older", "opened": True, "then": "It is open."}
        assert ran == ["older"]

    def test_when_excel_does_not_open_it_the_user_is_told_how(
        self, fake: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        def busy(command: str, arguments: list[str]) -> None:
            raise RuntimeError("Excel is busy")

        monkeypatch.setattr(wizards, "_open_in_excel", busy)
        assert wizards.wizard_open(case="x") == {
            "case": "x", "opened": False, "reason": "Excel is busy", "then": "Open it by hand.",
        }

    def test_the_path_with_the_windows_users_name_is_not_passed_on(
        self, fake: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        def refused(command: str, arguments: list[str]) -> None:
            assert arguments[0] == "C:\\Users\\Ann\\Cases\\x.cyber.json"
            raise RuntimeError(f"There is no file {arguments[0]}.")

        monkeypatch.setattr(wizards, "_open_in_excel", refused)
        answer = wizards.wizard_open(case="x.cyber.json")
        assert answer["reason"] == "There is no file x.cyber.json."
        assert "Ann" not in json.dumps(answer)

    @pytest.mark.parametrize(("said", "problem"), [
        ('{"ok": true}', None),
        ('{"ok": false, "errors": [{"message": "Another wizard is open."}]}', "Another wizard is open"),
        ("-2146826259", "did not open"),
    ])
    def test_the_command_is_run_and_its_answer_read(self, said: str, problem: str | None) -> None:
        from modelrisk_mcp.bridge.excel import ExcelBridge

        ran: list[Any] = []

        class Api:
            def Run(self, *a: str) -> str:  # noqa: N802
                ran.append(a)
                return said

        bridge = ExcelBridge(auto_launch=False)
        bridge._ensure = lambda: type("App", (), {"api": Api()})()  # type: ignore[method-assign]
        if problem is None:
            bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], None)
        else:
            with pytest.raises(Exception, match=problem):
                bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], None)
        assert ran == [("MRS_OpenCyberWizard", "x", "en")]

    def test_an_excel_without_the_add_in_gets_it_loaded_once(self, tmp_path: Path) -> None:
        from modelrisk_mcp.bridge.excel import ExcelBridge

        xll = tmp_path / "Wizards.xll"
        xll.write_bytes(b"")
        loaded: list[str] = []

        class Api:
            def Run(self, *a: str) -> str:  # noqa: N802
                if not loaded:
                    raise RuntimeError("no such macro")
                return '{"ok": true}'

            def RegisterXLL(self, path: str) -> bool:  # noqa: N802
                loaded.append(path)
                return True

        bridge = ExcelBridge(auto_launch=False)
        bridge._ensure = lambda: type("App", (), {"api": Api()})()  # type: ignore[method-assign]
        bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], xll)
        assert loaded == [str(xll)]

    def test_an_older_add_in_in_excel_is_named(self, tmp_path: Path) -> None:
        from modelrisk_mcp.bridge.excel import ExcelBridge

        xll = tmp_path / "Wizards.xll"
        xll.write_bytes(b"")

        class Api:
            def Run(self, *a: str) -> str:  # noqa: N802
                raise RuntimeError("no such macro")

            def RegisterXLL(self, path: str) -> bool:  # noqa: N802
                return True

        bridge = ExcelBridge(auto_launch=False)
        bridge._ensure = lambda: type("App", (), {"api": Api()})()  # type: ignore[method-assign]
        with pytest.raises(Exception, match="may be an older version"):
            bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], xll)

    @pytest.mark.parametrize("case", ["closed", "start screen", "workbook open", "no launcher", "launcher fails", "never answers"])
    def test_without_excel_modelrisk_is_started_through_its_launcher(
        self, case: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from modelrisk_mcp.bridge import excel

        clock = [0.0]
        monkeypatch.setattr(excel.time, "monotonic", lambda: clock[0])
        monkeypatch.setattr(excel.time, "sleep", lambda s: clock.__setitem__(0, clock[0] + s))
        did: list[str] = []

        class BusyError(Exception):
            hresult = -2147418111

        class Workbooks:
            @property
            def Count(self) -> int:  # noqa: N802
                if clock[0] < 12:  # still starting: refuses the first calls
                    raise BusyError
                return did.count("workbook")

            def Add(self) -> None:  # noqa: N802
                did.append("workbook")

        def in_table() -> Any:
            there = case == "start screen" or (case != "never answers" and "launcher" in did and clock[0] >= 10)
            return type("Excel", (), {"Workbooks": Workbooks()})() if there else None

        monkeypatch.setattr(excel, "_excel_without_workbook", in_table)
        monkeypatch.setattr(excel, "_modelrisk_launcher", lambda: None if case == "no launcher" else tmp_path / "ModelRisk.exe")

        def start(*a: Any, **k: Any) -> None:
            if case == "launcher fails":
                raise PermissionError
            did.append("launcher")

        monkeypatch.setattr(excel.subprocess, "Popen", start)
        bridge = excel.ExcelBridge(auto_launch=True)
        monkeypatch.setattr(bridge, "_load_xlwings", lambda: None)
        monkeypatch.setattr(bridge, "_attach_active", lambda: object() if case == "workbook open" else None)

        if case == "never answers":
            with pytest.raises(Exception, match="does not answer yet"):
                bridge._start_through_launcher()
            assert (did, clock[0]) == (["launcher"], 45.0)
            return
        bridge._start_through_launcher()
        assert did == {"closed": ["launcher", "workbook"], "start screen": ["workbook"]}.get(case, [])

        # for a wizard, an Excel that is started here (and no other) stays behind the user's window to the end
        class Behind:
            def __init__(self) -> None:
                did.append("front window noted")

            def keep(self) -> None:
                did.append("kept behind")

        monkeypatch.setattr(excel, "_BehindTheUsersWindow", Behind)
        did.clear()
        clock[0] = 0.0
        bridge._start_through_launcher(behind=True)
        if case == "closed":
            assert did[:3] == ["front window noted", "launcher", "kept behind"]
            assert did[-2:] == ["workbook", "kept behind"]
        else:
            assert did == {"start screen": ["workbook"], "launcher fails": ["front window noted"]}.get(case, [])

    def test_open_wizard_starts_excel_behind_the_users_window(self, monkeypatch: pytest.MonkeyPatch) -> None:
        from modelrisk_mcp.bridge import excel

        asked: list[Any] = []
        bridge = excel.ExcelBridge(auto_launch=True)
        monkeypatch.setattr(bridge, "_start_through_launcher", lambda *a, **k: asked.append(k))
        monkeypatch.setattr(bridge, "_run_or_load", lambda *a: '{"ok": true}')
        bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], None)
        assert asked == [{"behind": True}]

    @pytest.mark.parametrize("refusals", [2, 1000])
    def test_a_busy_excel_is_asked_again_and_then_given_up(
        self, refusals: int, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from modelrisk_mcp.bridge import excel

        xll = tmp_path / "Wizards.xll"
        xll.write_bytes(b"")
        calls: list[str] = []
        clock = [0.0]
        monkeypatch.setattr(excel.time, "monotonic", lambda: clock[0])
        monkeypatch.setattr(excel.time, "sleep", lambda s: clock.__setitem__(0, clock[0] + s))

        class BusyError(Exception):
            hresult = -2147418111

        class Api:
            def Run(self, *a: str) -> str:  # noqa: N802
                calls.append("run")
                if len(calls) <= refusals:
                    raise BusyError
                return '{"ok": true}'

            def RegisterXLL(self, path: str) -> bool:  # noqa: N802
                raise AssertionError("a busy Excel has its add-ins")

        bridge = excel.ExcelBridge(auto_launch=False)
        bridge._ensure = lambda: type("App", (), {"api": Api()})()  # type: ignore[method-assign]
        if refusals < 10:
            bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], xll)
            assert len(calls) == refusals + 1
        else:
            with pytest.raises(Exception, match="Excel is busy: a cell is being edited"):
                bridge.open_wizard("MRS_OpenCyberWizard", ["x", "en"], xll)
            assert clock[0] == 5.0

    def test_xlwings_gives_up_only_while_a_wizard_is_opened(self) -> None:
        from modelrisk_mcp.bridge.excel import _few_attempts

        windows = pytest.importorskip("xlwings._xlwindows")
        before = windows.N_COM_ATTEMPTS
        with pytest.raises(RuntimeError), _few_attempts(3):
            assert windows.N_COM_ATTEMPTS == 3
            raise RuntimeError
        assert windows.N_COM_ATTEMPTS == before


def _listed(environment: dict[str, str]) -> dict[str, Any]:
    """What a server started with these variables offers."""
    code = (
        "import asyncio, json, sys\n"
        "from modelrisk_mcp.server import mcp\n"
        "async def go():\n"
        "    tools = await mcp.list_tools(); prompts = await mcp.list_prompts()\n"
        "    resources = [str(r.uri) for r in await mcp.list_resources()] + [t.uri_template for t in await mcp.list_resource_templates()]\n"
        "    names = [p.name for p in prompts]\n"
        "    text = await mcp.get_prompt('fill-in-a-wizard') if 'fill-in-a-wizard' in names else None\n"
        "    asked = {n: [(await mcp.get_prompt(n, a)).messages[0].content.text for a in ({'question': 'Хватит ли {капитала}?'}, None)] for n in ('calculate-a-risk', 'poschitat-risk') if n in names}\n"
        "    print(json.dumps({'tools': {t.name: [t.description, t.input_schema] for t in tools}, 'prompts': names, 'asked': asked,\n"
        "        'titles': {p.name: p.title for p in prompts}, 'marks': {t.name: [t.title, t.annotations and t.annotations.model_dump(by_alias=True, exclude_none=True), t.meta] for t in tools},\n"
        "        'resources': resources, 'text': text and text.messages[0].content.text, 'instructions': mcp.instructions,\n"
        "        'excel': 'modelrisk_mcp.tools.reading' in sys.modules}))\n"
        "asyncio.run(go())\n"
    )
    done = subprocess.run(
        [sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8", timeout=120,
        env={**{k: v for k, v in os.environ.items() if not k.startswith("MODELRISK_")}, "PYTHONIOENCODING": "utf-8", **environment},
    )
    assert done.returncode == 0, done.stderr
    return dict(json.loads(done.stdout.splitlines()[-1]))


class TestProfiles:
    def test_the_wizards_profile_offers_the_seven_and_nothing_that_touches_a_workbook(self, fake: Path) -> None:
        got = _listed({"MODELRISK_MCP_PROFILE": "wizards", wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]})
        assert set(got["tools"]) == SEVEN
        assert set(got["prompts"]) == WIZARD_PROMPTS
        assert got["resources"] == []
        assert got["excel"] is False
        assert "Call wizard_open right after wizard_start" in got["instructions"]
        # described by the installed Wizards, not by this package
        assert got["tools"]["wizard_put"][0] == "ModelRisk: Helper's text for wizard_put"
        assert got["tools"]["wizard_put"][1]["properties"] == {"only": {"type": "string"}}
        assert got["text"] == "The helper's prompt."

    def test_without_the_helper_the_wizards_profile_still_answers(self, tmp_path: Path) -> None:
        got = _listed({"MODELRISK_MCP_PROFILE": "wizards", wizards_helper.HELPER_VARIABLE: str(tmp_path / "missing.exe")})
        assert set(got["tools"]) == SEVEN
        assert all(d.startswith("ModelRisk: ") for d, _ in got["tools"].values())
        assert "wizard_start" in got["text"]

    def test_the_default_profile_adds_the_seven_only_when_the_helper_is_there(self, fake: Path, tmp_path: Path) -> None:
        without = _listed({wizards_helper.HELPER_VARIABLE: str(tmp_path / "missing.exe")})
        assert len(without["tools"]) == 59
        assert not WIZARD_PROMPTS & set(without["prompts"])
        assert "wizard" not in without["instructions"]
        with_it = _listed({wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]})
        assert set(with_it["tools"]) == set(without["tools"]) | SEVEN
        assert set(with_it["prompts"]) == set(without["prompts"]) | WIZARD_PROMPTS
        assert with_it["resources"] == without["resources"] != []

    def test_the_option_sets_the_profile_before_the_server_loads(self, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setenv("MODELRISK_MCP_PROFILE", "default")
        seen: list[str | None] = []
        monkeypatch.setattr(cli, "_run_stdio", lambda: seen.append(os.environ.get("MODELRISK_MCP_PROFILE")))
        cli.main(["--profile", "wizards"])
        assert seen == ["wizards"]


class TestFound:
    """What an app shows the AI before any of the tools is loaded, and a way in that does not depend on it."""

    def test_the_first_512_characters_say_what_this_is_and_when_to_call_it(self, fake: Path) -> None:
        from modelrisk_mcp.server import WHEN

        assert len(WHEN) <= 512
        for word in ("Monte Carlo", "risk", "insurance portfolio", "reinsurance", "cyber", "project", "budget", "investment",
                     "wizard_list", "before you calculate", "Мастера ModelRisk", "окупится ли", "в плохой год"):
            assert word in WHEN
        helper = {wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]}
        for profile in ({"MODELRISK_MCP_PROFILE": "wizards"}, {}):
            said = _listed({**profile, **helper})["instructions"]
            assert said.startswith(WHEN)
            assert "Not for a plain sum" in said
            # Claude Code cut at this length until version 2.1.296
            assert len(said) <= 2048
            # hosts take praise, or a wish to be preferred, for manipulation
            assert not re.search(r"\b(best|better|prefer\w*|powerful|superior|always use|instead of other)\b", said, re.IGNORECASE)

    def test_the_tools_say_truly_what_they_do_and_only_the_first_is_always_loaded(self, fake: Path) -> None:
        marks = _listed({"MODELRISK_MCP_PROFILE": "wizards", wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]})["marks"]
        assert {n for n, (_, hints, _) in marks.items() if hints["readOnlyHint"]} == {"wizard_list", "wizard_next", "wizard_review"}
        assert {n for n, (_, hints, _) in marks.items() if hints["destructiveHint"]} == {"wizard_put"}
        assert not any(hints["openWorldHint"] for _, hints, _ in marks.values())
        # they outlive the helper's own texts, which replace the title and the description
        assert marks["wizard_list"][0] == "T wizard_list"
        assert {n: meta for n, (_, _, meta) in marks.items() if meta} == {"wizard_list": {"anthropic/alwaysLoad": True}}

    def test_every_tool_has_a_title_and_hints(self) -> None:
        assert set(wizards.TITLES) == set(wizards.HINTS) == set(wizards.DESCRIPTIONS) == SEVEN

    def test_a_question_goes_to_the_wizards_from_the_apps_menu(self, fake: Path) -> None:
        got = _listed({"MODELRISK_MCP_PROFILE": "wizards", wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]})
        assert got["titles"]["poschitat-risk"] == "Посчитать риск в Мастере ModelRisk"
        assert got["titles"]["calculate-a-risk"] == "Calculate a risk in a ModelRisk wizard"
        for name in ("calculate-a-risk", "poschitat-risk"):
            with_it, without = got["asked"][name]
            assert "\n\n" + "Хватит ли {капитала}?" + "\n\n" in with_it
            assert "{" not in without
            for text in (with_it, without):
                assert "`wizard_list`" in text
                assert set(re.findall(r"wizard_\w+", text)) <= SEVEN


def _served(host: str, environment: dict[str, str]) -> tuple[set[str], str]:
    """The tools of an HTTP server on this address, and what it said on the way; nothing listens."""
    code = (
        "import asyncio, json, uvicorn\n"
        "uvicorn.run = lambda *a, **k: None\n"
        "from modelrisk_mcp import __main__ as cli\n"
        f"cli.main(['--transport', 'streamable-http', '--host', {host!r}])\n"
        "from modelrisk_mcp.server import mcp\n"
        "print(json.dumps([t.name for t in asyncio.run(mcp.list_tools())]))\n"
    )
    done = subprocess.run(
        [sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8", timeout=120,
        env={**{k: v for k, v in os.environ.items() if not k.startswith("MODELRISK_")}, "PYTHONIOENCODING": "utf-8", **environment},
    )
    assert done.returncode == 0, done.stderr
    return set(json.loads(done.stdout.splitlines()[-1])), done.stderr


class TestNetwork:
    """On a network the general tools stay as they were, and the wizard tools come only with their
    own profile and a token."""

    def _run(self, host: str, token: str | None) -> None:
        cli._run_http(transport="streamable-http", host=host, port=1, mount_path=None, token=token)

    @pytest.fixture(autouse=True)
    def _this_pc(self, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr(config, "on_a_network", False)

    def test_the_general_tools_are_offered_as_before_and_without_the_seven(self, fake: Path) -> None:
        tools, said = _served("0.0.0.0", {wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]})
        assert len(tools) == 59
        assert not tools & SEVEN
        assert "WARNING: starting HTTP transport on a non-loopback host without a bearer token" in said

    def test_on_this_pc_the_seven_are_there_over_http_too(self, fake: Path) -> None:
        tools, said = _served("127.0.0.1", {wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE]})
        assert tools >= SEVEN
        assert "WARNING" not in said

    def test_the_wizards_profile_offers_the_seven_on_a_network(self, fake: Path) -> None:
        tools, _ = _served("0.0.0.0", {
            wizards_helper.HELPER_VARIABLE: os.environ[wizards_helper.HELPER_VARIABLE], "MODELRISK_MCP_PROFILE": "wizards", "MODELRISK_MCP_TOKEN": "secret"})
        assert tools == SEVEN

    def test_the_wizard_tools_need_a_token_on_a_network(self, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setenv("MODELRISK_MCP_PROFILE", "wizards")
        monkeypatch.delenv("MODELRISK_MCP_TOKEN", raising=False)
        with pytest.raises(SystemExit, match="--token"):
            self._run("0.0.0.0", None)

    @pytest.mark.parametrize(("host", "token", "profile"), [("127.0.0.1", None, "default"), ("localhost", None, "default"), ("0.0.0.0", "secret", "wizards"), ("0.0.0.0", None, "default"), ("0.0.0.0", "secret", "default")])
    def test_what_is_allowed_starts(self, host: str, token: str | None, profile: str, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]) -> None:
        import uvicorn

        monkeypatch.setenv("MODELRISK_MCP_PROFILE", profile)
        started: list[str] = []
        monkeypatch.setattr(uvicorn, "run", lambda app, host, **_: started.append(host))
        self._run(host, token)
        assert started == [host]
        # as in 0.4.5: a warning, only without a token and only away from 127.0.0.1
        assert ("WARNING" in capsys.readouterr().err) == (host != "127.0.0.1" and token is None)
