"""An Excel that starts for a wizard stays under the window the user is in. Real windows, far outside
the screen and never activated; only which window has the keyboard is told by the test."""

from __future__ import annotations

import itertools
import sys
from collections.abc import Callable, Iterator

import pytest

if sys.platform != "win32":
    pytest.skip("windows of Windows", allow_module_level=True)

win32con = pytest.importorskip("win32con")
win32gui = pytest.importorskip("win32gui")

from modelrisk_mcp.bridge.excel import _BehindTheUsersWindow  # noqa: E402

EXCEL, CHAT = "ModelRiskMcpTestExcel", "ModelRiskMcpTestChat"
_registered: list[str] = []


class Desk:
    """The test's windows, and the one that has the keyboard."""

    def __init__(self) -> None:
        self.windows: dict[str, int] = {}
        self.active = 0
        self.may_activate = True

    def open(self, name: str, kind: str = EXCEL, style: int = 0) -> int:
        self.windows[name] = win32gui.CreateWindowEx(
            win32con.WS_EX_NOACTIVATE | win32con.WS_EX_TOOLWINDOW | style, kind, name,
            win32con.WS_POPUP | win32con.WS_VISIBLE, -32000, -32000, 60, 40, 0, 0, 0, None,
        )
        win32gui.SetWindowPos(
            self.windows[name], win32con.HWND_TOPMOST if style else win32con.HWND_TOP, 0, 0, 0, 0,
            win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE,
        )
        return self.windows[name]

    def activate(self, window: int) -> None:
        if not self.may_activate:
            raise OSError("access denied")
        self.active = window

    def order(self) -> list[str]:
        """From the top down."""
        seen: list[int] = []
        win32gui.EnumWindows(lambda h, _: seen.append(h) or True, None)
        names = {h: n for n, h in self.windows.items()}
        return [names[h] for h in seen if h in names]


@pytest.fixture
def desk(monkeypatch: pytest.MonkeyPatch) -> Iterator[Desk]:
    for name in (EXCEL, CHAT):
        if name not in _registered:
            c = win32gui.WNDCLASS()
            c.lpszClassName = name
            c.lpfnWndProc = {}
            win32gui.RegisterClass(c)
            _registered.append(name)
    d = Desk()
    monkeypatch.setattr(_BehindTheUsersWindow, "excel_class", EXCEL)
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: d.active)
    monkeypatch.setattr(win32gui, "SetForegroundWindow", d.activate)
    yield d
    for h in d.windows.values():
        if win32gui.IsWindow(h):
            win32gui.DestroyWindow(h)


def _started(d: Desk, **chat: int) -> _BehindTheUsersWindow:
    d.open("other Excel")
    d.active = d.open("chat", CHAT, **chat)
    win32gui.SetWindowPos(
        d.windows["other Excel"], win32con.HWND_TOP, 0, 0, 0, 0,
        win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE,
    )
    return _BehindTheUsersWindow()


def test_every_window_of_the_new_excel_goes_under_the_chat_and_no_other(desk: Desk) -> None:
    behind = _started(desk)
    desk.open("start screen")
    behind.keep()
    assert desk.order() == ["other Excel", "chat", "start screen"]
    desk.open("Book1")
    desk.open("notes", CHAT)
    behind.keep()
    assert desk.order() == ["notes", "other Excel", "chat", "Book1", "start screen"]
    # raised by Excel itself while it starts
    for name in ("start screen", "Book1"):
        win32gui.SetWindowPos(desk.windows[name], win32con.HWND_TOP, 0, 0, 0, 0, 0x13)
    behind.keep()
    assert desk.order() == ["notes", "other Excel", "chat", "Book1", "start screen"]
    assert desk.active == desk.windows["chat"]
    assert win32gui.GetWindowRect(desk.windows["Book1"]) == (-32000, -32000, -31940, -31960)


def test_the_keyboard_goes_back_once_and_then_the_user_decides(desk: Desk) -> None:
    behind = _started(desk)
    desk.active = desk.open("Book1")
    behind.keep()
    assert desk.active == desk.windows["chat"]
    assert desk.order() == ["other Excel", "chat", "Book1"]
    # now the user clicks Excel
    desk.active = desk.windows["Book1"]
    win32gui.SetWindowPos(desk.active, win32con.HWND_TOP, 0, 0, 0, 0, 0x13)
    for _ in range(3):
        behind.keep()
    assert desk.active == desk.windows["Book1"]
    assert desk.order() == ["Book1", "other Excel", "chat"]


def test_an_excel_that_keeps_the_keyboard_stays_in_view(desk: Desk) -> None:
    behind = _started(desk)
    desk.may_activate = False
    desk.active = desk.open("Book1")
    for _ in range(3):
        behind.keep()
    assert desk.order() == ["Book1", "other Excel", "chat"]


def test_an_excel_that_asks_something_stays_in_view(desk: Desk) -> None:
    behind = _started(desk)
    win32gui.EnableWindow(desk.open("Book1"), False)  # as while its dialog is open
    behind.keep()
    assert desk.order() == ["Book1", "other Excel", "chat"]


def _always_on_top(d: Desk) -> _BehindTheUsersWindow:
    return _started(d, style=win32con.WS_EX_TOPMOST)


def _nothing_in_front(d: Desk) -> _BehindTheUsersWindow:
    _started(d)
    d.active = 0
    return _BehindTheUsersWindow()


def _the_desktop(d: Desk) -> _BehindTheUsersWindow:
    _started(d)
    d.active = win32gui.GetDesktopWindow()
    kinds = itertools.repeat("Progman")
    real, win32gui.GetClassName = win32gui.GetClassName, lambda h: next(kinds)
    try:
        return _BehindTheUsersWindow()
    finally:
        win32gui.GetClassName = real


def _closed(d: Desk) -> _BehindTheUsersWindow:
    behind = _started(d)
    win32gui.DestroyWindow(d.windows.pop("chat"))
    return behind


@pytest.mark.parametrize("start", [_always_on_top, _nothing_in_front, _the_desktop, _closed])
def test_with_no_window_to_stay_behind_excel_opens_as_ever(desk: Desk, start: Callable[[Desk], _BehindTheUsersWindow]) -> None:
    behind = start(desk)
    book = desk.open("Book1")
    behind.keep()
    assert [n for n in desk.order() if n != "chat"] == ["Book1", "other Excel"]
    assert not win32gui.GetWindowLong(book, win32con.GWL_EXSTYLE) & win32con.WS_EX_TOPMOST
