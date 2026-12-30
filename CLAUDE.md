# Working preferences for Claude on this repo

Read this before doing work on `modelrisk-mcp`.

## Git push policy

**Always do `git push` yourself.** Don't ask the user to switch to PowerShell and run it. The credential dialog works reliably from the bash/PowerShell shell Claude uses, provided the repo-local credential helper is set to `manager`:

```bash
git config --local credential.https://github.com.helper "manager"
```

That's already configured for `modelrisk-mcp` and shouldn't need to be re-set. If a push hangs, it's almost always Git Credential Manager waiting on the OS chooser — wait it out or check the user's screen for the dialog. **Don't fall back to telling the user to push manually.**

The standard sequence after a tagged commit:

```
git push origin main
git push origin <new-tag>
gh run watch <run-id> --repo vosesoftware/modelrisk-mcp --exit-status
```

## Before every release: the real-Excel tests

GitHub's machines have no Excel and no ModelRisk, so `tests/integration` skips there. Run it on a PC that has both, after the version bump and before the tag. Close Excel first:

```
.venv/Scripts/python.exe scripts/real_excel_tests.py --wizards-example <recorded case .json>
```

It starts Excel the way the server does, runs every real-Excel test, closes that Excel, and writes `tests/integration/real-excel-run.json`. Commit that file with the release. A skipped test counts as a failure. The wizard tests use the installed ModelRisk Wizards; `--wizards <folder>` takes another build.

The record is only valid for the code it was made with. After any change under `src/` or `tests/integration/`, or to `pyproject.toml` or `uv.lock`, run it again. Never edit the record by hand.

## Release pipeline (automated)

Pushing a tag `v*.*.*` or `v*.*.*-*` triggers `.github/workflows/release.yml`. First `real-excel-tests` checks the record described above; without a valid one nothing is built or published. Then five jobs run, all green-or-fail:

1. `build-wheel` — wheel + sdist via `uv build`
2. `build-windows-exe` — PyInstaller exe + obfuscation scan (release-blocker)
3. `publish-pypi` — wheel + sdist via OIDC trusted publishing, once both builds are green
4. `publish-mcp-registry` — `mcp-publisher` via GitHub OIDC against `registry.modelcontextprotocol.io`
5. `github-release` — assets attached to a GitHub Release page

After a tag pushes, watch the run with `gh run watch <id> --exit-status` and confirm all six jobs green. Then confirm the version appears on PyPI (`curl pypi.org/pypi/modelrisk-mcp/json | jq .info.version`) and on the MCP Registry.

## Quality gate before every commit

Always run all three before committing. No exceptions:

```
.venv/Scripts/python.exe -m pytest tests/unit -q
.venv/Scripts/python.exe -m ruff check src tests scripts
.venv/Scripts/python.exe -m mypy src
```

`mypy` runs on `src` only — running it on `tests/` surfaces a lot of test-time-only `type: ignore` lint noise that's not actionable.

## Version bumping

Bump in five places per release. They must all match or the registry verifier rejects:

- `src/modelrisk_mcp/__init__.py::__version__`
- `pyproject.toml::version`
- `server.json::version` AND `packages[0].version`
- `README.md`, the "Stable" line
- `uv.lock` (regenerates automatically on `uv sync --extra dev`)

The CHANGELOG entry under the new version header gets the user-facing summary.

## File-virtualisation gotcha (Microsoft Store Python + Claude Desktop)

With Microsoft's Python (`%LOCALAPPDATA%\Python\pythoncore-…\python.exe`) the `python` command alias is intercepted by Windows App Execution Aliases and goes to the Store stub instead of the real install. **Always use `py -m modelrisk_mcp ...` or the full path, never bare `python -m ...`.**

⛔ **Corrected 2026-09-29: the Store (MSIX) Claude Desktop does NOT share `%APPDATA%\Claude\`.** Its settings live in `%LOCALAPPDATA%\Packages\Claude_<publisher>\LocalCache\Roaming\Claude\`. Windows shows that folder as `%APPDATA%\Claude` only to processes INSIDE the Claude package, which includes every shell of a Claude Code session run from the desktop app. So a check made from such a session sees the folder and misleads you; Excel and ordinary terminals do not see it. Check the outside view with a WMI-started process (`Invoke-CimMethod Win32_Process -MethodName Create`). `install.py:_claude_desktop_store_dir` handles it.

## Stale-bug-report pattern

When the user (or Claude in a fresh session) reports a bug that references tools we deleted (`use_vba_helper_for_simulation`, `ensure_modelrisk_active` and the bitness-mismatch hypothesis), that's training-data drift — those tools were removed in v0.3.0-alpha.1 when we pivoted from ATL COM dispatch to the MRService.dll + XLL command surface. The MCP server's actual `tools/list` returns 59 tools, and seven `wizard_*` tools more where ModelRisk Wizards is installed; nothing named that way is registered.

## Architectural anchors

- Simulation kickoff: `Application.Run("VoseStartSimulCustom12", options_array)` then `Application.Run("VoseGetDataSZ12", session_name, save_path)`. The session-name format is `h<hwndExcel>_SaveResultsToFile_<book_name>`.
- Results read: ctypes against `MRService.dll`. Bundled activation key in `bridge/_keymat.py`; rotation script in `scripts/encode_activation_key.py`.
- Excel must be launched **interactively** (Start menu / taskbar) before the MCP server tries `run_simulation` — when launched programmatically, the XLL skips `xlAutoOpen` and the simulation commands aren't in Excel's `Application.Run` table.
- Real Excel returns `Range.formula` as **tuples**, not lists. `_as_2d` must accept both at every nesting level — a regression here silently collapses list-scans into single records (the alpha.11 fix). Don't regress this.
