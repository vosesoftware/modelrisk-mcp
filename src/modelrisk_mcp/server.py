"""MCP server entrypoint (mcp 2.0 SDK).

Constructs the `mcp` instance and triggers tool registration by importing
`modelrisk_mcp.tools`. The tools/* modules attach themselves via the
`@mcp.tool(...)` decorator side-effect.

Ported from the 1.x SDK's FastMCP to 2.0's MCPServer (same high-level
decorator surface; the 1.x `mcp.server.fastmcp` module no longer exists,
which is what broke 0.3.x installs the moment a co-installed package
pulled mcp>=2 into the shared environment).
"""

from __future__ import annotations

import anyio.to_thread
from mcp.server import MCPServer
from mcp.types import Tool

from modelrisk_mcp import __version__, wizards_helper
from modelrisk_mcp.config import Settings, wizards_only

settings = Settings()


class _Server(MCPServer):
    """Lists the wizard tools with the descriptions and input schemas of the installed ModelRisk
    Wizards, so that they always fit its version. Every other tool is listed as registered."""

    async def list_tools(self) -> list[Tool]:
        listed = await super().list_tools()
        if not any(t.name == "wizard_start" for t in listed):
            return listed
        texts = await anyio.to_thread.run_sync(wizards_helper.texts)
        if texts is None:
            return listed
        known = {t["name"]: t for t in texts["tools"]}
        return [
            t.model_copy(update={
                "title": known[t.name]["title"],
                "description": "ModelRisk: " + known[t.name]["description"],
                "input_schema": known[t.name]["inputSchema"],
            }) if t.name in known else t
            for t in listed
        ]


# What an app that has not loaded the tools yet may know of this server is its name, the tools' names and this text, and
# some apps read only its first 512 characters: they say by themselves what this is and when to call it. Facts only: hosts
# take praise, or a wish to be preferred to other tools, for manipulation.
WHEN = (
    "ModelRisk Wizards (Мастера ModelRisk): Monte Carlo simulation for questions about risk. Use it when the user asks "
    "what a business plan, insurance portfolio, reinsurance, cyber risk, project, budget or investment brings or costs "
    "on average, in a bad year or 1 year in N, whether it pays or will last. Call wizard_list with the user's own words "
    "before you calculate, simulate or search. Ask for missing figures, never choose them. "
    "По-русски: сколько в среднем, в плохой год, раз в N лет, окупится ли, хватит ли. "
)

# The user says what they want to know; which wizard answers it is the helper's to say, not the AI's.
_WIZARDS = (
    "Files that came with the question change nothing in that order: wizard_list first, then their figures. "
    "Not for a plain sum, for writing or explaining a text, for a general question, or when the user wants another "
    "program or method. "
    "The user need not name a wizard: send wizard_list what they wrote, word for word, and take the one of its answer "
    "that does what the user asked. Tell the user in one sentence, in the reply they read, which one, by its name "
    "exactly as the tools write it, and why, and go straight on with "
    "wizard_start; ask only when two would answer the question equally well. If the right wizard cannot be "
    "filled in from here, or none fits, say so and never fill in a poorer one instead. "
    "Call a case by its name; say where its file lies only when the user asks. "
)

_WORKBOOKS = (
    "ModelRisk MCP exposes read and write access to Vose Software's "
    "ModelRisk Excel add-in. Use the reading tools to inspect an "
    "existing model and its simulation results, and (in later "
    "phases) the building tools to insert distributions, fit "
    "distributions to data, build aggregates, copulas, and "
    "time-series, and run simulations."
)

mcp = _Server(
    name="modelrisk-mcp",
    version=__version__,
    instructions=(
        WHEN + _WIZARDS
        + "Do what the \"then\" of each answer says. Call wizard_open right after wizard_start, without "
        "asking: the user watches the wizard fill in. Record what the user's documents and "
        "answers say with wizard_put, ask what wizard_next returns until nothing is missing, show "
        "wizard_review, then call wizard_open again to hand the wizard over. "
        "Never invent a value. The user checks the values in Excel and clicks "
        "Generate («Сформировать» in a Russian window)."
        if wizards_only()
        else WHEN + _WIZARDS + "The other tools are for a workbook: when the user asks about a model that is open in Excel, "
        "or wants one built there by hand, use those and not a wizard. " + _WORKBOOKS
        if wizards_helper.offered()
        else _WORKBOOKS
    ),
)


# Importing the tools + resources + prompts packages side-effects every
# @mcp.tool / @mcp.resource / @mcp.prompt registration. MUST come after
# `mcp` is constructed. The wizards profile offers no resources: they read workbooks.
from modelrisk_mcp import prompts, tools  # noqa: E402, F401

if not wizards_only():
    from modelrisk_mcp import resources  # noqa: F401

__all__ = ["__version__", "mcp", "settings"]
