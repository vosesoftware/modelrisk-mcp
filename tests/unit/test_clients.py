"""Which MCP clients `install` / `status` find, and where each keeps its settings.

Every test builds a fake machine under tmp_path: a home folder, %APPDATA%,
%LOCALAPPDATA% with a Store package folder. Nothing touches the real
Claude, Cursor or VS Code settings of the machine running the tests.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import pytest

import modelrisk_mcp.install as install_mod
from modelrisk_mcp.install import (
    InstallError,
    discover_clients,
    install,
    known_clients,
    select_clients,
    status,
)


@pytest.fixture
def machine(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    home, roaming, local = tmp_path / "home", tmp_path / "Roaming", tmp_path / "Local"
    for d in (home, roaming, local):
        d.mkdir()
    monkeypatch.setattr(install_mod.sys, "platform", "win32")
    monkeypatch.setattr(install_mod, "_home", lambda: home)
    monkeypatch.setattr(install_mod, "_claude_cli", lambda: None)
    monkeypatch.setenv("APPDATA", str(roaming))
    monkeypatch.setenv("LOCALAPPDATA", str(local))
    return tmp_path


def _store_folder(machine: Path) -> Path:
    folder = machine / "Local" / "Packages" / "Claude_pzs8sxrjxfjjc" / "LocalCache" / "Roaming" / "Claude"
    folder.mkdir(parents=True)
    return folder


def _ids(targets: list[install_mod.ClientTarget]) -> list[str]:
    return [t.id for t in targets]


class TestClaudeDesktop:
    def test_store_build_is_found_in_its_package_folder(self, machine: Path) -> None:
        """The Store build's settings are only in its package folder for
        anything outside the package (Excel, a terminal): %APPDATA%\\Claude
        does not exist there, and a file written to it is never read."""
        folder = _store_folder(machine)
        desktop = [t for t in discover_clients() if t.id == "claude-desktop"]
        assert len(desktop) == 1
        assert desktop[0].config_path == folder / "claude_desktop_config.json"
        assert not (machine / "Roaming" / "Claude").exists()

    def test_classic_install_is_found_in_appdata(self, machine: Path) -> None:
        (machine / "Roaming" / "Claude").mkdir()
        desktop = [t for t in discover_clients() if t.id == "claude-desktop"]
        assert desktop[0].config_path == machine / "Roaming" / "Claude" / "claude_desktop_config.json"

    def test_both_installs_are_two_targets(self, machine: Path) -> None:
        _store_folder(machine)
        (machine / "Roaming" / "Claude").mkdir()
        assert _ids(discover_clients())[:2] == ["claude-desktop", "claude-desktop-classic"]

    def test_neither_means_not_installed(self, machine: Path) -> None:
        assert "claude-desktop" not in _ids(discover_clients())
        assert "claude-desktop" in _ids(known_clients())   # still listed by status


class TestOtherClients:
    def test_each_is_found_by_its_settings_folder(self, machine: Path) -> None:
        home = machine / "home"
        for d in (home / ".cursor", machine / "Roaming" / "Code" / "User",
                  home / ".codeium" / "windsurf", home / ".gemini", home / ".lmstudio"):
            d.mkdir(parents=True)
        assert _ids(discover_clients()) == ["cursor", "vscode", "windsurf", "gemini-cli", "lm-studio"]

    def test_claude_code_needs_its_file_or_its_cli(self, machine: Path,
                                                    monkeypatch: pytest.MonkeyPatch) -> None:
        assert "claude-code" not in _ids(discover_clients())
        (machine / "home" / ".claude.json").write_text("{}", encoding="utf-8")
        assert "claude-code" in _ids(discover_clients())

    def test_vscode_entry_is_stdio_under_servers(self, machine: Path) -> None:
        (machine / "Roaming" / "Code" / "User").mkdir(parents=True)
        vscode = select_clients(["vscode"])
        results = install(clients=vscode, server_entry={"command": "C:/x/modelrisk-mcp.exe"})
        assert results[0].action == "added"
        data = json.loads((machine / "Roaming" / "Code" / "User" / "mcp.json").read_text(encoding="utf-8"))
        assert data == {"servers": {"modelrisk": {"type": "stdio", "command": "C:/x/modelrisk-mcp.exe"}}}

    def test_cursor_entry_is_the_plain_mcpservers_shape(self, machine: Path) -> None:
        (machine / "home" / ".cursor").mkdir()
        install(clients=select_clients(["cursor"]), server_entry={"command": "C:/x/modelrisk-mcp.exe"})
        data = json.loads((machine / "home" / ".cursor" / "mcp.json").read_text(encoding="utf-8"))
        assert data == {"mcpServers": {"modelrisk": {"command": "C:/x/modelrisk-mcp.exe"}}}


class TestSelectClients:
    def test_unknown_id_is_an_error(self, machine: Path) -> None:
        with pytest.raises(InstallError, match="Unknown client"):
            select_clients(["notepad"])

    def test_known_but_absent_is_an_error_not_a_skip(self, machine: Path) -> None:
        with pytest.raises(InstallError, match="not installed"):
            select_clients(["lm-studio"])


class TestStatus:
    def test_each_state(self, machine: Path) -> None:
        home = machine / "home"
        exe = machine / "bin" / "modelrisk-mcp.exe"
        exe.parent.mkdir()
        exe.write_bytes(b"")
        (home / ".cursor").mkdir()
        (home / ".cursor" / "mcp.json").write_text(
            json.dumps({"mcpServers": {"modelrisk": {"command": str(exe)}}}), encoding="utf-8")
        (home / ".gemini").mkdir()
        (home / ".gemini" / "settings.json").write_text(
            json.dumps({"mcpServers": {"modelrisk": {"command": str(machine / "gone.exe")}}}), encoding="utf-8")
        (home / ".codeium" / "windsurf").mkdir(parents=True)
        (home / ".codeium" / "windsurf" / "mcp_config.json").write_text("{,}", encoding="utf-8")
        (machine / "Roaming" / "Code" / "User").mkdir(parents=True)
        rows = {r["id"]: r for r in status()}
        assert rows["cursor"]["state"] == "added" and rows["cursor"]["command"] == str(exe)
        assert rows["gemini-cli"]["state"] == "broken"
        assert rows["windsurf"]["state"] == "unreadable"
        assert rows["vscode"]["state"] == "not_added"
        assert rows["lm-studio"] == {**rows["lm-studio"], "installed": False, "state": "not_installed"}

    def test_cli_json_is_the_contract(self, machine: Path, capsys: pytest.CaptureFixture[str],
                                      monkeypatch: pytest.MonkeyPatch) -> None:
        _store_folder(machine)
        monkeypatch.setattr(install_mod, "resolve_server_entry", lambda profile=None: {"command": "C:/x/modelrisk-mcp.exe"})
        from modelrisk_mcp.__main__ import main
        with pytest.raises(SystemExit) as exc:
            main(["status", "--json"])
        assert exc.value.code == 0
        out = json.loads(capsys.readouterr().out)
        assert out["version"] == 1 and out["server"] == "modelrisk"
        assert out["entry"] == {"command": "C:/x/modelrisk-mcp.exe"}
        desktop = next(c for c in out["clients"] if c["id"] == "claude-desktop")
        assert desktop["installed"] and desktop["state"] == "not_added"
        assert "LocalCache" in desktop["config_path"]


class TestProfile:
    @pytest.mark.parametrize("on_path", [True, False])
    def test_install_status_uninstall(self, on_path: bool, machine: Path, monkeypatch: pytest.MonkeyPatch,
                                      capsys: pytest.CaptureFixture[str]) -> None:
        from modelrisk_mcp.__main__ import main

        def run(*argv: str) -> str:
            with pytest.raises(SystemExit) as exc:
                main(list(argv))
            assert exc.value.code == 0
            return capsys.readouterr().out

        exe = machine / "bin" / "modelrisk-mcp.exe"
        exe.parent.mkdir()
        exe.write_bytes(b"")
        monkeypatch.setattr(install_mod.shutil, "which",
                            lambda name: str(exe) if on_path and name == "modelrisk-mcp" else None)
        entry = {"command": str(exe)} if on_path else {"command": sys.executable, "args": ["-m", "modelrisk_mcp"]}
        only = {**entry, "args": [*entry.get("args", []), "--profile", "wizards"]}
        settings = machine / "home" / ".cursor" / "mcp.json"
        settings.parent.mkdir()
        settings.write_text(json.dumps({"mcpServers": {"other": {"command": "y"}}}), encoding="utf-8")

        def servers() -> dict[str, object]:
            return dict(json.loads(settings.read_text(encoding="utf-8"))["mcpServers"])

        def row() -> dict[str, object]:
            return next(dict(c) for c in json.loads(run("status", "--json"))["clients"] if c["id"] == "cursor")

        run("install", "--profile", "wizards")
        assert servers() == {"other": {"command": "y"}, "modelrisk": only}
        assert (row()["state"], row()["profile"]) == ("added", "wizards")
        assert "the wizard tools only" in run("status")
        # an app that is connected keeps its entry until --force, in both directions
        assert "with the wizard tools only. Re-run with --force to connect all the tools instead" in run("install")
        assert servers()["modelrisk"] == only
        run("install", "--force")
        assert servers()["modelrisk"] == entry and row()["profile"] == "default"
        assert "the wizard tools only" not in run("status")
        assert "with all the tools. Re-run with --force to connect the wizard tools only" in run(
            "install", "--profile", "wizards")
        assert servers()["modelrisk"] == entry
        run("install", "--profile", "wizards", "--force")
        assert servers()["modelrisk"] == only
        run("uninstall")
        assert servers() == {"other": {"command": "y"}}
        assert (row()["state"], row()["profile"]) == ("not_added", None)

    def test_claude_code_gets_the_words_through_its_command_line(self, machine: Path,
                                                                 monkeypatch: pytest.MonkeyPatch) -> None:
        import subprocess
        calls: list[list[str]] = []
        monkeypatch.setattr(install_mod, "_claude_cli", lambda: "C:/bin/claude.exe")
        monkeypatch.setattr(install_mod.shutil, "which", lambda name: f"C:/bin/{name}.exe")
        monkeypatch.setattr(subprocess, "run", lambda command, **_: (
            calls.append(command), subprocess.CompletedProcess(command, 0, "", ""))[1])
        install_mod.install(clients=select_clients(["claude-code"]), profile="wizards")
        assert calls == [["C:/bin/claude.exe", "mcp", "add", "modelrisk", "--scope", "user", "--",
                          "C:/bin/modelrisk-mcp.exe", "--profile", "wizards"]]

    def test_the_standalone_exe(self, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr(install_mod.sys, "frozen", True, raising=False)
        monkeypatch.setattr(install_mod.sys, "executable", "C:/x/modelrisk-mcp.exe")
        assert install_mod.resolve_server_entry("wizards") == {
            "command": "C:/x/modelrisk-mcp.exe", "args": ["--profile", "wizards"]}

    @pytest.mark.parametrize(("entry", "profile"), [
        ({"command": "x"}, "default"),
        ({"command": "x", "args": ["--profile", "wizards"]}, "wizards"),
        ({"command": "x", "args": ["--profile=wizards"]}, "wizards"),
        ({"command": "x", "args": ["--profile"]}, "default"),
        ({"command": "x", "env": {"MODELRISK_MCP_PROFILE": "Wizards"}}, "wizards"),
        ({"command": "x", "env": {"MODELRISK_MCP_PROFILE": "wizards"}, "args": ["--profile", "default"]}, "default"),
        ({"command": "x", "args": "--profile wizards", "env": []}, "default"),
        ("x", "default"),
    ])
    def test_the_profile_of_an_entry(self, entry: object, profile: str) -> None:
        assert install_mod.entry_profile(entry) == profile

    def test_a_python_without_the_module_is_broken(self, machine: Path) -> None:
        """What the 0.5.0 manual led to where the entry starts Python."""
        settings = machine / "home" / ".cursor" / "mcp.json"
        settings.parent.mkdir()
        for args, state in ((["--profile", "wizards"], "broken"), (["-m", "modelrisk_mcp", "--profile", "wizards"], "added")):
            settings.write_text(json.dumps({"mcpServers": {"modelrisk": {"command": sys.executable, "args": args}}}), encoding="utf-8")
            row = next(r for r in status() if r["id"] == "cursor")
            assert (row["state"], row["profile"]) == (state, "wizards")


class TestCliClientFilter:
    def test_install_touches_only_the_named_client(self, machine: Path,
                                                    monkeypatch: pytest.MonkeyPatch) -> None:
        home = machine / "home"
        (home / ".cursor").mkdir()
        (home / ".gemini").mkdir()
        monkeypatch.setattr(install_mod, "resolve_server_entry", lambda profile=None: {"command": "C:/x/modelrisk-mcp.exe"})
        from modelrisk_mcp.__main__ import main
        with pytest.raises(SystemExit) as exc:
            main(["install", "--client", "cursor"])
        assert exc.value.code == 0
        assert (home / ".cursor" / "mcp.json").is_file()
        assert not (home / ".gemini" / "settings.json").exists()

    def test_uninstall_named_client(self, machine: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        home = machine / "home"
        (home / ".cursor").mkdir()
        (home / ".cursor" / "mcp.json").write_text(
            json.dumps({"mcpServers": {"modelrisk": {"command": "x"}, "other": {"command": "y"}}}),
            encoding="utf-8")
        from modelrisk_mcp.__main__ import main
        with pytest.raises(SystemExit) as exc:
            main(["uninstall", "--client", "cursor"])
        assert exc.value.code == 0
        data = json.loads((home / ".cursor" / "mcp.json").read_text(encoding="utf-8"))
        assert data == {"mcpServers": {"other": {"command": "y"}}}
