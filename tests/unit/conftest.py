"""When its process ends, xlwings force-closes every Excel without a workbook window it can see. A test run
must never close an Excel of the person at this PC, so that step is taken out before any test."""

from __future__ import annotations

import atexit

try:
    from xlwings import _xlwindows
except ImportError:  # not on Windows
    pass
else:
    atexit.unregister(_xlwindows.cleanup)
