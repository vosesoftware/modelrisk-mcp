"""Brings the notes of earlier GitHub releases in line with CHANGELOG.md.

A release's notes are the change log as it was then (release.yml). When a line of it is corrected later, the notes keep
the old one. This finds the lines that were corrected between two states of the change log and replaces them in the notes
of every release; nothing else in the notes changes. The workflow "Release notes" runs it.

    python scripts/release_notes.py <older commit or tag> <newer commit or tag> [--write]
"""

from __future__ import annotations

import difflib
import json
import subprocess
import sys

REPOSITORY = "vosesoftware/modelrisk-mcp"


def corrected(older: str, newer: str) -> dict[str, str]:
    """The lines that were replaced one by one; lines that were added or taken out are no correction."""
    a, b = older.splitlines(), newer.splitlines()
    pairs = {}
    for what, a1, a2, b1, b2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if what == "replace" and a2 - a1 == b2 - b1:
            pairs.update({old: new for old, new in zip(a[a1:a2], b[b1:b2], strict=True) if old.strip()})
    return pairs


def rewritten(notes: str, pairs: dict[str, str]) -> tuple[str, int]:
    """The notes with those lines replaced, each keeping its own line end, and how many there were."""
    lines, n = notes.splitlines(keepends=True), 0
    for i, line in enumerate(lines):
        text = line.rstrip("\r\n")
        if text in pairs:
            lines[i], n = pairs[text] + line[len(text):], n + 1
    return "".join(lines), n


def _run(*command: str, given: str | None = None) -> str:
    return subprocess.run(command, input=given, capture_output=True, text=True, encoding="utf-8", check=True).stdout


def main(older: str, newer: str, write: bool) -> None:
    pairs = corrected(_run("git", "show", f"{older}:CHANGELOG.md"), _run("git", "show", f"{newer}:CHANGELOG.md"))
    print(f"{len(pairs)} corrected lines")
    releases = [r for page in json.loads(_run("gh", "api", "--paginate", "--slurp", f"repos/{REPOSITORY}/releases?per_page=100")) for r in page]
    for release in releases:
        notes, n = rewritten(release["body"] or "", pairs)
        if n == 0:
            continue
        print(f"{release['tag_name']}: {n}")
        if write:
            # "latest" stays where it is
            sent = json.dumps({"body": notes, "make_latest": "false"})
            _run("gh", "api", "--method", "PATCH", f"repos/{REPOSITORY}/releases/{release['id']}", "--input", "-", "--silent", given=sent)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], "--write" in sys.argv[3:])
