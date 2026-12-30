"""wizard_open in a real Excel: the one wizard tool that needs Excel.

It fills in the recorded example, opens it through the server and looks for the wizard's window.
The Excel is one it starts and closes itself, without add-ins, so that the Wizards.xll beside the
helper program is the one that loads: Excel takes only one add-in of a name.

Skipped while another Excel is running, and without the paths that test_wizards_real_helper.py
needs. scripts/real_excel_tests.py provides both.
"""

from __future__ import annotations

import gc
import json
import os
import time
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import Any

import pytest

from modelrisk_mcp import wizards_helper
from tests.integration.test_wizards_real_helper import EXAMPLE, _call

_helper = wizards_helper.find_helper()

pytestmark = pytest.mark.skipif(
    not EXAMPLE or _helper is None or not (_helper.parent / "Wizards.xll").is_file(),
    reason="needs ModelRisk Wizards (Wizards.xll and its helper program) and its recorded example",
)

WM_CLOSE, WM_COMMAND, ID_OK = 0x10, 0x111, 1


def _windows(pid: int, kind: str) -> list[int]:
    """The visible top windows of a process whose class name starts with `kind`."""
    import win32gui
    import win32process

    found: list[int] = []

    def look(window: int, _: Any) -> None:
        if (
            win32process.GetWindowThreadProcessId(window)[1] == pid
            and win32gui.IsWindowVisible(window)
            and win32gui.GetClassName(window).startswith(kind)
        ):
            found.append(window)

    win32gui.EnumWindows(look, None)
    return found


def _wizard(pid: int) -> list[int]:
    """The wizard's window: WPF's, with a title."""
    import win32gui

    return [w for w in _windows(pid, "HwndWrapper") if win32gui.GetWindowText(w)]


def _within(seconds: float, true: Callable[[], bool]) -> bool:
    give_up = time.monotonic() + seconds
    while not true():
        if time.monotonic() >= give_up:
            return False
        time.sleep(0.3)
    return True


def _close_wizard(pid: int) -> bool:
    import win32gui

    for window in _wizard(pid):
        win32gui.PostMessage(window, WM_CLOSE, 0, 0)

    def gone() -> bool:
        for question in _windows(pid, "#32770"):  # discard the changes?
            win32gui.PostMessage(question, WM_COMMAND, ID_OK, 0)
        return not _wizard(pid)

    return _within(15, gone)


@pytest.fixture
def excel_of_its_own() -> Iterator[int]:
    import win32api
    import win32com.client
    import win32con
    import win32process

    from modelrisk_mcp.bridge.excel import _excel_without_workbook

    if _excel_without_workbook() is not None:
        pytest.skip("another Excel is running")
    app = win32com.client.DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    process = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE, False, pid)
    try:
        app.Visible = True
        app.DisplayAlerts = False
        app.Workbooks.Add()
        yield pid
    finally:
        import win32event

        _close_wizard(pid)
        try:
            for book in list(app.Workbooks):
                book.Close(False)
            app.Quit()
        except Exception as exc:
            print(f"Excel {pid} did not close by itself: {exc}")
        del app
        gc.collect()
        if win32event.WaitForSingleObject(process, 20_000) != win32event.WAIT_OBJECT_0:
            win32api.TerminateProcess(process, 1)
            pytest.fail("Excel did not quit within 20 seconds after the wizard; the test ended it.")


async def test_the_filled_in_wizard_opens(excel_of_its_own: int, tmp_path: Path) -> None:
    from modelrisk_mcp.server import mcp

    pid = excel_of_its_own
    case = ""
    for call in json.loads(Path(EXAMPLE).read_text(encoding="utf-8"))["calls"]:
        place = {"case": case} if case else {"folder": str(tmp_path)}
        result = await _call(mcp, call["tool"], {**call["arguments"], **place})
        case = case or result["case"]
    assert os.path.isfile(case)
    assert not _wizard(pid)

    answer = await _call(mcp, "wizard_open", {"case": case})
    assert answer["opened"] is True, answer
    assert _within(60, lambda: bool(_wizard(pid))), "the answer was that it opened, but no window came"

    again = await _call(mcp, "wizard_open", {"case": case})
    assert again["opened"] is True, again  # the window shows the case already
    assert len(_wizard(pid)) == 1, "no second window"
    assert _close_wizard(pid)
