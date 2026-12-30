"""What this repository and the package on PyPI show to anybody who reads them.

The server's own texts are in English. A person's question, a file's name and what the installed ModelRisk Wizards says
about its tools come in whatever language they are in, at run time, and are never kept here."""

from __future__ import annotations

import locale
import re
import subprocess
import unicodedata
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[2]

# Latin letters with every accent; Greek ones stand for parameters
SCRIPTS = ("LATIN ", "GREEK ", "MICRO ", "SUPERSCRIPT ", "MODIFIER ")

# The languages a text may name: German and French as examples of decimal commas. "Polish" is what is done to a chart.
NAMED = {"english", "german", "french", "polish", "american"}


def _files() -> dict[str, str]:
    """Every text file that is, or is about to be, in the repository."""
    try:
        done = subprocess.run(
            ["git", "ls-files", "--cached", "--others", "--exclude-standard"],
            cwd=ROOT, capture_output=True, text=True, encoding="utf-8", check=True, timeout=60,
        )
    except (OSError, subprocess.SubprocessError):
        pytest.skip("not a git checkout")
    texts = {}
    for name in done.stdout.splitlines():
        path = ROOT / name
        if not path.is_file():
            continue
        content = path.read_bytes()
        if b"\0" not in content:
            texts[name] = content.decode("utf-8")
    assert len(texts) > 150, "the check has to see the repository"
    assert {"README.md", "CHANGELOG.md", "server.json", "src/modelrisk_mcp/server.py"} <= set(texts)
    return texts


def _foreign(text: str) -> set[str]:
    return {c for c in text if ord(c) > 0x7F and c.isalpha() and not unicodedata.name(c, "").startswith(SCRIPTS)}


def _languages(text: str) -> set[str]:
    # the names of languages that Python's own table of locales knows
    known = {n for n in locale.locale_alias if n.isalpha() and len(n) > 4 and locale.locale_alias[n].split(".")[0] not in ("C", "")}
    return {w for w in re.findall(r"[^\W\d_]+", text.lower()) if w in known} - NAMED


def test_the_texts_are_in_the_latin_script() -> None:
    found = {name: sorted(_foreign(name + text)) for name, text in _files().items()}
    assert {n: f for n, f in found.items() if f} == {}


def test_no_text_names_a_language_beyond_the_examples() -> None:
    found = {name: sorted(_languages(name + " " + text)) for name, text in _files().items() if not name.endswith(Path(__file__).name)}
    assert {n: f for n, f in found.items() if f} == {}


def test_the_checks_see_what_they_look_for() -> None:
    assert _foreign("naïve Łódź, λ = 5 µm, 10ⁿ") == set()
    assert len(_foreign("\u65e5\u672c \u05d0 \u0e01")) == 4
    assert _languages("the same in Japanese, or German") == {"japanese"}
