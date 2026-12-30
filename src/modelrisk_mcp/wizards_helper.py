"""The door to ModelRisk Wizards' own helper program.

The seven `wizard_*` tools (tools/wizards.py) hold no rules of their own. What a
wizard needs, which values are valid, the questions and every text come from
`Wizards.Assistant.exe`, which ModelRisk Wizards installs next to its add-in. Each
call starts it, writes one JSON request to its stdin and reads one JSON answer
from its stdout. The state is the case file on disk.
"""

from __future__ import annotations

import contextlib
import json
import os
import re
import subprocess
import sys
import threading
from pathlib import Path
from typing import Any

from modelrisk_mcp import config
from modelrisk_mcp.errors import ModelRiskMCPError

CONTRACT_VERSION = 1
HELPER_FILE = "Wizards.Assistant.exe"
HELPER_VARIABLE = "MODELRISK_WIZARDS_ASSISTANT"
# The setup writes the program's path to HKCU\Software\<vendor>\ModelRisk Wizards.
VENDOR = "Vose Software"
PRODUCT = "ModelRisk Wizards"
REGISTRY_VALUE = "Assistant"
EXCEL_OPTIONS = (
    r"Software\Microsoft\Office\16.0\Excel\Options",
    r"Software\Microsoft\Office\15.0\Excel\Options",
)
CALL_TIMEOUT = 120.0
# The helper itself may take 30 seconds.
DESCRIBE_TIMEOUT = 45.0


class WizardsNotInstalledError(ModelRiskMCPError):
    """ModelRisk Wizards, or a version of it with the helper, is not on this computer."""


class WizardsHelperError(ModelRiskMCPError):
    """The helper refused the request, or could not be asked. `code` is the helper's."""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(f"{message} [{code}]")
        self.code = code


# ----------------------------------------------------------------------
# Finding it
# ----------------------------------------------------------------------


def _registered() -> list[Path]:
    """Where the setup says it is, under whichever vendor's name, then beside each Wizards.xll that
    Excel loads."""
    if sys.platform != "win32":
        return []
    import winreg

    vendors = [VENDOR]
    with contextlib.suppress(OSError), winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Software") as software:
        for i in range(winreg.QueryInfoKey(software)[0]):
            name = winreg.EnumKey(software, i)
            if name != VENDOR:
                vendors.append(name)
    found: list[Path] = []
    for vendor in vendors:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\{vendor}\{PRODUCT}") as key:
                value, _ = winreg.QueryValueEx(key, REGISTRY_VALUE)
        except OSError:
            continue
        if isinstance(value, str) and value:
            found.append(Path(value))
    for key_path in EXCEL_OPTIONS:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                names = winreg.QueryInfoKey(key)[1]
                values = [winreg.EnumValue(key, i) for i in range(names)]
        except OSError:
            continue
        for name, value, _ in values:
            if re.fullmatch(r"OPEN\d*", name) and isinstance(value, str):
                xll = re.search(r'([A-Za-z]:\\[^"]*\\Wizards\.xll)', value, re.IGNORECASE)
                if xll:
                    found.append(Path(xll.group(1)).parent / HELPER_FILE)
    return found


def find_helper() -> Path | None:
    """The helper program, or None. MODELRISK_WIZARDS_ASSISTANT, when set, is the only place looked at."""
    named = os.environ.get(HELPER_VARIABLE, "").strip().strip('"')
    if named:
        path = Path(named)
        return path if path.is_file() else None
    return next((p for p in _registered() if p.is_file()), None)


# ----------------------------------------------------------------------
# Asking it
# ----------------------------------------------------------------------


def offered() -> bool:
    """Whether the wizard tools and their prompt register. Without the helper, and on a network, the
    default profile stays as it was. The wizards profile offers them always; without the helper each
    call says what has to be installed."""
    return config.wizards_only() or (not config.on_a_network and find_helper() is not None)


def _end(process: subprocess.Popen[bytes]) -> None:
    """Ends the helper with the programs it started. Killing the helper alone would leave those
    running, and they hold the pipes open: reading them would then wait for that."""
    if sys.platform == "win32":
        with contextlib.suppress(OSError, subprocess.TimeoutExpired):
            subprocess.run(
                ["taskkill", "/PID", str(process.pid), "/T", "/F"],
                capture_output=True,
                timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW,
                check=False,
            )
    with contextlib.suppress(OSError):
        process.kill()
    with contextlib.suppress(OSError, ValueError, subprocess.TimeoutExpired):
        process.communicate(timeout=5)


def _run(helper: Path, sent: bytes, timeout: float) -> tuple[bytes, bytes, int]:
    """What the helper wrote and its exit code; TimeoutExpired, with nothing left running, when it takes too long."""
    process = subprocess.Popen(
        [str(helper)],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        cwd=helper.parent,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    try:
        out, err = process.communicate(sent, timeout=timeout)
    except BaseException:
        _end(process)
        raise
    return out, err, process.returncode


def call(request: str, arguments: dict[str, Any], timeout: float = CALL_TIMEOUT) -> dict[str, Any]:
    """One request to the helper: its result, or an error with the helper's own message."""
    helper = find_helper()
    if helper is None:
        raise WizardsNotInstalledError(
            "ModelRisk Wizards with the AI assistant was not found on this computer. Install the "
            "current version of ModelRisk Wizards, or set MODELRISK_WIZARDS_ASSISTANT to the full "
            "path of Wizards.Assistant.exe."
        )
    sent = json.dumps(
        {"contractVersion": CONTRACT_VERSION, "request": request, "arguments": arguments},
        ensure_ascii=False,
    )
    try:
        out, err, exit_code = _run(helper, sent.encode("utf-8"), timeout)
    except subprocess.TimeoutExpired as exc:
        raise WizardsHelperError(
            "TIMEOUT", f"ModelRisk Wizards did not answer within {timeout:.0f} seconds. Try again."
        ) from exc
    except OSError as exc:
        raise WizardsHelperError("NOT_STARTED", f"{helper} could not be started: {exc}") from exc
    try:
        answer = json.loads(out.decode("utf-8-sig"))
        if answer["ok"] is True:
            result = answer["result"]
            if isinstance(result, dict):
                return result
        error = answer["error"]
        code, message = str(error["code"]), str(error["message"])
    except (UnicodeDecodeError, ValueError, KeyError, TypeError) as exc:
        said = err.decode("utf-8", "replace").strip()[:300]
        raise WizardsHelperError(
            "NO_ANSWER", f"{helper.name} gave no valid answer (exit code {exit_code}). {said}".strip()
        ) from exc
    raise WizardsHelperError(code, message)


# ----------------------------------------------------------------------
# What it says about the tools
# ----------------------------------------------------------------------

_texts: dict[str, Any] | None = None
_texts_lock = threading.Lock()


def texts() -> dict[str, Any] | None:
    """The helper's own descriptions, input schemas and guiding prompt (its `describe` answer).

    Asked for when a client first lists the tools, not when the server starts. None while the
    helper cannot be asked: the generic texts in tools/wizards.py then stand, and the next listing
    asks again."""
    global _texts
    with _texts_lock:
        if _texts is None and find_helper() is not None:
            try:
                _texts = call("describe", {}, timeout=DESCRIBE_TIMEOUT)
            except ModelRiskMCPError:
                return None
        return _texts


def forget_texts() -> None:
    """For tests: ask the helper again."""
    global _texts
    with _texts_lock:
        _texts = None
