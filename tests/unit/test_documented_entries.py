"""Every settings entry that the README and the guides show is started once, and so is every entry
that `modelrisk-mcp install` writes. The 0.5.0 manual said to add `"args": ["--profile", "wizards"]`
without naming a command: right for modelrisk-mcp.exe, but a Python started that way ends at once.

Excel is not needed: a server only lists its tools here."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import sysconfig
import threading
from functools import cache
from pathlib import Path
from typing import Any

import pytest

from modelrisk_mcp import install as install_mod
from modelrisk_mcp import wizards_helper
from modelrisk_mcp.install import entry_profile, resolve_server_entry

ROOT = Path(__file__).resolve().parents[2]
PAGES = ["README.md", *sorted(p.relative_to(ROOT).as_posix() for p in (ROOT / "docs").glob("*.md"))]
WIZARDS = {"wizard_list", "wizard_start", "wizard_open", "wizard_add_source", "wizard_put", "wizard_next", "wizard_review"}

_BLOCK = re.compile(r"^```json\n(.*?)^```", re.MULTILINE | re.DOTALL)
_INLINE = re.compile(r"`([^`\n]*\"args\"[^`\n]*)`")


def entries_in(text: str) -> list[dict[str, Any]]:
    """The entries a page shows, in its blocks and inside its sentences. One that gives `args` and
    no command is an error: what belongs in `args` depends on the command."""
    text = text.replace("\r\n", "\n")
    found: list[dict[str, Any]] = []
    for block in _BLOCK.findall(text):
        shown = json.loads(block if block.lstrip().startswith("{") else "{" + block + "}")
        servers = shown.get("mcpServers", shown.get("servers"))
        found += [shown] if servers is None else servers.values()
    found += [json.loads(s if s.startswith("{") else "{" + s + "}") for s in _INLINE.findall(text)]
    for entry in found:
        assert "command" in entry, f"args without the command they belong to: {entry}"
    assert text.count('"args"') == sum("args" in e for e in found), "an entry that this test does not read"
    return found


def _script() -> str:
    """modelrisk-mcp in the Scripts folder of the Python that runs the tests."""
    script = shutil.which("modelrisk-mcp", path=sysconfig.get_path("scripts"))
    assert script, "install the package first: uv sync --extra dev"
    return script


def command_of(entry: dict[str, Any]) -> tuple[str, ...]:
    """What the entry starts, with this PC's programs in place of the paths that a reader fills in.
    `uvx` and `uv run` stay out: they would download."""
    args = [str(a) for a in entry.get("args", [])]
    program = Path(entry["command"]).name.lower().removesuffix(".exe")
    if program == "modelrisk-mcp":
        return (_script(), *args)
    if program == "python":
        return (sys.executable, *args)
    if program == "uvx" and args[:1] == ["modelrisk-mcp"]:
        return (_script(), *args[1:])
    if program == "uv" and args[:2] == ["run", "--directory"] and args[3:4] == ["python"]:
        return (sys.executable, *args[4:])
    raise AssertionError(f"an entry that this test cannot start: {entry}")


@cache
def tools_of(command: tuple[str, ...]) -> frozenset[str]:
    """Starts the server as an app does and returns the names of its tools."""
    env = {k: v for k, v in os.environ.items() if not k.startswith("MODELRISK_")}
    env[wizards_helper.HELPER_VARIABLE] = str(ROOT / "no-such-helper.exe")
    server = subprocess.Popen(
        command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, cwd=ROOT,
        text=True, encoding="utf-8",
    )
    assert server.stdin and server.stdout and server.stderr
    guard = threading.Timer(90, server.kill)
    guard.start()
    try:
        hello = {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "test", "version": "1"}}
        messages: list[dict[str, Any]] = [
            {"id": 1, "method": "initialize", "params": hello}, {"method": "notifications/initialized"},
            {"id": 2, "method": "tools/list"},
        ]
        try:
            for message in messages:
                server.stdin.write(json.dumps({"jsonrpc": "2.0", **message}) + "\n")
                server.stdin.flush()
        except OSError:
            pass  # it has already ended; its last words follow below
        for line in server.stdout:
            answer = json.loads(line)
            if answer.get("id") == 2:
                return frozenset(t["name"] for t in answer["result"]["tools"])
        raise AssertionError(f"the server ended without an answer: {server.stderr.read().strip()[:300]}")
    finally:
        guard.cancel()
        server.kill()
        server.communicate()


def check(entry: dict[str, Any]) -> None:
    names = tools_of(command_of(entry))
    if entry_profile(entry) == "wizards":
        assert names == WIZARDS
    else:
        assert len(names) == 59 and not names & WIZARDS  # no ModelRisk Wizards in this test


def _shown(page: str) -> list[dict[str, Any]]:
    return entries_in((ROOT / page).read_text(encoding="utf-8"))


@pytest.mark.parametrize("page", PAGES)
def test_the_entries_of_a_page_start(page: str) -> None:
    for entry in _shown(page):
        check(entry)


def test_the_entries_are_found() -> None:
    """So that the test above cannot pass because it has read nothing."""
    found = {page: len(_shown(page)) for page in PAGES}
    assert {p: n for p, n in found.items() if n} == {
        "README.md": 5, "docs/claude-code.md": 1, "docs/claude-desktop.md": 5, "docs/user-manual.md": 2}
    for page in ("README.md", "docs/user-manual.md"):
        commands = {Path(e["command"]).name for e in _shown(page) if entry_profile(e) == "wizards"}
        assert commands == {"modelrisk-mcp.exe", "python.exe"}, page


@pytest.mark.parametrize("profile", [None, "default", "wizards"])
@pytest.mark.parametrize("on_path", [True, False])
def test_what_install_writes_starts(on_path: bool, profile: str | None, monkeypatch: pytest.MonkeyPatch) -> None:
    script = _script()
    monkeypatch.delattr(install_mod.sys, "frozen", raising=False)
    monkeypatch.setattr(install_mod.shutil, "which", lambda name: script if on_path else None)
    entry = resolve_server_entry(profile)
    monkeypatch.undo()
    assert entry["command"] == (script if on_path else sys.executable)
    assert entry_profile(entry) == (profile or "default")
    names = tools_of((entry["command"], *entry.get("args", [])))
    assert names == WIZARDS if profile == "wizards" else len(names) == 59


def test_a_wrong_entry_is_caught() -> None:
    with pytest.raises(AssertionError, match="without the command"):
        entries_in('add `"args": ["--profile", "wizards"]` to the entry')
    with pytest.raises(AssertionError, match=r"(?i)unknown option"):
        check({"command": "C:/path/to/python.exe", "args": ["--profile", "wizards"]})
