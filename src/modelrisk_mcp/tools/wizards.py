"""Seven tools that fill in a ModelRisk wizard from the user's documents and answers.

They pass each call on to the helper program of ModelRisk Wizards (wizards_helper.py),
which holds the questions, the limits and the checks. The descriptions here are generic;
the helper's own replace them when a client lists the tools (server.py).

There is no tool that generates the workbook: the user checks the values in the wizard
and clicks Generate.
"""

from __future__ import annotations

from typing import Annotated, Any, Literal

from mcp.types import ToolAnnotations
from pydantic import BaseModel, ConfigDict, Field

from modelrisk_mcp import wizards_helper
from modelrisk_mcp.server import mcp

# A figure as the document writes it. Some models send a bare number all the same.
Written = str | int | float | bool


class WizardValue(BaseModel):
    """One value. The names are the helper's; one it does not know goes through, so that the
    helper can refuse that value alone and say which names are valid."""

    model_config = ConfigDict(extra="allow")

    input: str | None = None
    value: Written | None = None
    low: Written | None = None
    likely: Written | None = None
    high: Written | None = None
    confidence: str | None = None
    scale: str | None = None
    unit: str | None = None
    source: str | None = None
    location: str | None = None
    quote: str | None = None
    note: str | None = None
    # what other places give for the same thing: the helper lays them before the user
    others: list[dict[str, Any]] | None = None
    assumption: bool | None = None
    starting_point: bool | None = Field(default=None, alias="startingPoint")
    chosen: bool | None = None
    keep: bool | None = None
    rate: Written | None = None
    rate_source: str | None = Field(default=None, alias="rateSource")


class WizardItem(BaseModel):
    """One item to add to a list of the case, or to take out."""

    model_config = ConfigDict(extra="allow")

    action: str | None = None
    list: str | None = None
    name: str | None = None
    library: str | None = None
    id: str | None = None
    source: str | None = None
    location: str | None = None
    quote: str | None = None
    steps: bool | None = None
    # action "import": how a long list comes in, as rows of text or as a file the user chooses in the window
    import_: dict[str, Any] | None = Field(default=None, alias="import")


CaseArg = Annotated[str, Field(description='The case, as wizard_start returned it in "case".')]


def _ask(request: str, **arguments: Any) -> dict[str, Any]:
    return wizards_helper.call(request, {k: v for k, v in arguments.items() if v is not None})


def _sent(rows: list[Any] | None) -> list[dict[str, Any]] | None:
    return None if rows is None else [r.model_dump(by_alias=True, exclude_unset=True) for r in rows]


def wizard_list(
    search: Annotated[str | None, Field(description=(
        "The user's question in their own words and language: the first message as they wrote it, and a sentence on what "
        "their documents are about. Not translated, not shortened, no wizard's name added."
    ))] = None,
    language: Literal["en", "ru"] | None = None,
) -> dict[str, Any]:
    return _ask("wizard_list", search=search, language=language)


def wizard_start(
    wizard: str | None = None,
    name: str | None = None,
    file: str | None = None,
    folder: str | None = None,
    language: Literal["en", "ru"] | None = None,
) -> dict[str, Any]:
    return _ask("wizard_start", wizard=wizard, name=name, file=file, folder=folder, language=language)


def wizard_next(case: CaseArg, most: int | None = None) -> dict[str, Any]:
    return _ask("wizard_next", case=case, most=most)


def wizard_add_source(
    case: CaseArg,
    name: str,
    type: Literal["document", "conversation"],
    date: str | None = None,
    suppliedBy: str | None = None,  # noqa: N803 - the contract's name
) -> dict[str, Any]:
    return _ask("wizard_add_source", case=case, name=name, type=type, date=date, suppliedBy=suppliedBy)


def wizard_put(
    case: CaseArg,
    values: list[WizardValue] | None = None,
    items: list[WizardItem] | None = None,
) -> dict[str, Any]:
    return _ask("wizard_put", case=case, values=_sent(values), items=_sent(items))


def wizard_review(case: CaseArg, estimate: bool | None = None) -> dict[str, Any]:
    return _ask("wizard_review", case=case, estimate=estimate)


def wizard_open(case: CaseArg) -> dict[str, Any]:
    ready = _ask("wizard_open", case=case)
    if ready.get("windowOpen"):
        # A window shows the case already and follows its file. Excel takes no calls while a wizard is open.
        return {"case": ready["case"], "opened": True, "then": ready["whenOpened"]}
    try:
        _open_in_excel(str(ready["command"]), [str(a) for a in ready["arguments"]])
    except Exception as exc:
        # Whatever kept Excel from opening it, the case is saved and the user can open it by hand. Excel's words name the
        # file by its path, which holds the Windows user's name: the case is named as the helper names it.
        reason = (str(exc) or type(exc).__name__).replace(str(ready["arguments"][0]), str(ready["case"]))
        return {"case": ready["case"], "opened": False, "reason": reason, "then": ready["whenNotOpened"]}
    return {"case": ready["case"], "opened": True, "then": ready["whenOpened"]}


def _open_in_excel(command: str, arguments: list[str]) -> None:
    from modelrisk_mcp.bridge.excel import ExcelBridge

    helper = wizards_helper.find_helper()
    ExcelBridge().open_wizard(command, arguments, None if helper is None else helper.parent / "Wizards.xll")


DESCRIPTIONS: dict[str, tuple[Any, str]] = {
    "wizard_list": (wizard_list, (
        "Call this before you calculate, simulate or search, when the user asks what something uncertain brings or costs on "
        "average, how bad a bad year or 1 year in N is, whether it pays or will last: a company's plan, insurance, reinsurance, "
        "a captive, a policy renewal, cyber risk, a project, budget, investment, reserves, stock. They need not name a wizard or "
        "this program: \"Can we finish by October within the budget?\", \"What could our insurance portfolio lose in a 1-in-100 "
        "year?\", «Окупится ли линия, если продажи пойдут хуже?», «Сколько страховщик заработает в среднем и сколько потеряет в "
        "плохой год?». Send their own words as search: the wizard to fill in comes back with the reason. Without search it lists "
        "all. Not for a plain sum, a text or a general question, or when the user wants another method."
    )),
    "wizard_start": (wizard_start, "Start a case for a wizard under a name, or go on with a saved case file. Call wizard_open right after it."),
    "wizard_next": (wizard_next, "Get the next questions that a case still needs answered."),
    "wizard_add_source": (wizard_add_source, "Register a document or the conversation as a source of values."),
    "wizard_put": (wizard_put, "Record values with their sources, and add or remove items of the case."),
    "wizard_review": (wizard_review, "Show what is missing, the assumptions and a first estimate."),
    "wizard_open": (wizard_open, "Open the wizard in Excel with this case: right after wizard_start for the user to watch, and once more after the review to hand it over. The user checks it and clicks Generate («Сформировать» in a Russian window)."),
}


TITLES: dict[str, str] = {
    "wizard_list": "Start a question about risk",
    "wizard_start": "Start or reopen a case",
    "wizard_next": "Get the next questions",
    "wizard_add_source": "Register a source",
    "wizard_put": "Record values",
    "wizard_review": "Review the case",
    "wizard_open": "Open the wizard",
}

# What a call does to the computer; apps decide by it when to ask the user first. The three that read write no file.
# wizard_put replaces values recorded before and takes items out of the case, so it is not only adding. None of them
# reaches beyond this computer.
_READS = ToolAnnotations(read_only_hint=True, destructive_hint=False, idempotent_hint=True, open_world_hint=False)
_ADDS = ToolAnnotations(read_only_hint=False, destructive_hint=False, open_world_hint=False)
_CHANGES = ToolAnnotations(read_only_hint=False, destructive_hint=True, open_world_hint=False)
HINTS: dict[str, ToolAnnotations] = {
    "wizard_list": _READS,
    "wizard_start": _ADDS,
    "wizard_next": _READS,
    "wizard_add_source": _ADDS,
    "wizard_put": _CHANGES,
    "wizard_review": _READS,
    "wizard_open": _ADDS,
}

# Claude Code leaves tools out until they are searched for; one with this mark is there from the start. Only the first
# tool has it, because each takes room in every conversation. An app that does not know the mark passes over it.
ENTRY = "wizard_list"
ALWAYS_LOADED: dict[str, Any] = {"anthropic/alwaysLoad": True}


def register() -> None:
    for name, (function, description) in DESCRIPTIONS.items():
        mcp.add_tool(
            function,
            name=name,
            title=TITLES[name],
            description="ModelRisk: " + description,
            annotations=HINTS[name],
            meta=ALWAYS_LOADED if name == ENTRY else None,
        )


if wizards_helper.offered():
    register()
