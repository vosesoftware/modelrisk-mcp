"""MCP tool registrations.

Importing this package side-effects every `@mcp.tool(...)` registration
into the shared FastMCP instance from `modelrisk_mcp.server`. Order
matters: the reading module is imported first because building/restore
depend on its `get_bridge` factory.

In the `wizards` profile only the wizard tools register.
"""

from modelrisk_mcp.config import wizards_only

if not wizards_only():
    from modelrisk_mcp.tools import (
        analysis,
        building,
        reading,
        restore,
        simulation,
        workflows,
    )
from modelrisk_mcp.tools import wizards

__all__ = [
    "analysis",
    "building",
    "reading",
    "restore",
    "simulation",
    "wizards",
    "workflows",
]
