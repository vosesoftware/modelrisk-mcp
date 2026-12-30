"""A corrected line of the change log reaches the notes of earlier releases, and nothing else in them changes."""

from __future__ import annotations

import importlib.util
from pathlib import Path

_spec = importlib.util.spec_from_file_location("release_notes", Path(__file__).resolve().parents[2] / "scripts" / "release_notes.py")
assert _spec is not None and _spec.loader is not None
release_notes = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(release_notes)

OLDER = "# Changelog\n\n## [2]\n\n- Two.\n- Tow more.\n\n## [1]\n\n- One.\n"
NEWER = "# Changelog\n\n## [3]\n\n- Three.\n\n## [2]\n\n- Two.\n- Two more.\n\n## [1]\n\n- One.\n"


def test_only_lines_that_were_corrected_count() -> None:
    assert release_notes.corrected(OLDER, NEWER) == {"- Tow more.": "- Two more."}
    assert release_notes.corrected(OLDER, OLDER) == {}


def test_the_notes_keep_every_other_line_and_their_line_ends() -> None:
    pairs = release_notes.corrected(OLDER, NEWER)
    assert release_notes.rewritten("## [2]\r\n- Tow more.\r\n- Tow more. Or not.\r\ncut o", pairs) == (
        "## [2]\r\n- Two more.\r\n- Tow more. Or not.\r\ncut o", 1)
    assert release_notes.rewritten("## [1]\n\n- One.", pairs) == ("## [1]\n\n- One.", 0)
