"""Prompt registrations (spec §7.6).

Importing this package side-effects every `@mcp.prompt(...)`
registration. Each prompt file exports `template: str` and
`description: str` per the spec.

In the `wizards` profile only the prompts for the wizards register.
"""

from modelrisk_mcp.config import wizards_only

if not wizards_only():
    from modelrisk_mcp.prompts import (
        add_uncertainty,
        audit_model,
        build_model,
        import_legacy_model,
        interpret_results,
    )
from modelrisk_mcp.prompts import calculate_a_risk, fill_in_a_wizard

__all__ = [
    "add_uncertainty",
    "audit_model",
    "build_model",
    "calculate_a_risk",
    "fill_in_a_wizard",
    "import_legacy_model",
    "interpret_results",
]
