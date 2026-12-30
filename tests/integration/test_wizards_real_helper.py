"""The wizard tools with the real helper program of ModelRisk Wizards.

Needs two paths, and is skipped without them:
- MODELRISK_WIZARDS_ASSISTANT: Wizards.Assistant.exe
- MODELRISK_WIZARDS_EXAMPLE: a recorded case, a file with calls and the values they must lead to.

    pytest tests/integration/test_wizards_real_helper.py
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

import pytest

from modelrisk_mcp import wizards_helper
from modelrisk_mcp.tools import wizards

EXAMPLE = os.environ.get("MODELRISK_WIZARDS_EXAMPLE", "")

pytestmark = pytest.mark.skipif(
    not EXAMPLE or not os.environ.get(wizards_helper.HELPER_VARIABLE),
    reason="needs ModelRisk Wizards' helper program and its recorded example",
)


@pytest.fixture(scope="module")
def server() -> Any:
    from modelrisk_mcp.server import mcp

    wizards_helper.forget_texts()
    return mcp


async def _call(server: Any, tool: str, arguments: dict[str, Any]) -> dict[str, Any]:
    """Through the server, as a client's call arrives: arguments checked, answer structured."""
    answer = await server.call_tool(tool, arguments)
    assert not answer.is_error, answer.content
    result = answer.structured_content
    assert isinstance(result, dict)
    return result


async def test_the_tools_take_what_the_helper_says_they_take(server: Any) -> None:
    listed = {t.name: t for t in await server.list_tools() if t.name.startswith("wizard_")}
    assert set(listed) == set(wizards.DESCRIPTIONS)
    for name, (function, generic) in wizards.DESCRIPTIONS.items():
        schema = listed[name].input_schema
        assert listed[name].description != "ModelRisk: " + generic
        import inspect

        mine = inspect.signature(function).parameters
        assert set(mine) == set(schema.get("properties", {})), name
    put = listed["wizard_put"].input_schema["properties"]
    for field, model in (("values", wizards.WizardValue), ("items", wizards.WizardItem)):
        names = {f.alias or n for n, f in model.model_fields.items()}
        assert names == set(put[field]["items"]["properties"]), field


async def test_the_example_is_filled_in_from_nothing(server: Any, tmp_path: Path) -> None:
    example = json.loads(Path(EXAMPLE).read_text(encoding="utf-8"))
    case = ""
    for call in example["calls"]:
        arguments = dict(call["arguments"])
        if case:
            arguments["case"] = case
        else:
            arguments["folder"] = str(tmp_path)
        result = await _call(server, call["tool"], arguments)
        case = case or result["case"]
        for answer in [*result.get("values", []), *result.get("items", [])]:
            assert answer["outcome"] in ("accepted", "corrected"), answer

    assert (await _call(server, "wizard_next", {"case": case}))["left"]["ready"] is True
    origins = {o["Path"]: o["Value"] for o in json.loads(Path(case).read_text(encoding="utf-8"))["Origins"]}
    assert {path: origins.get(path) for path in example["expected"]} == example["expected"]

    review = await _call(server, "wizard_review", {"case": case})
    assert review["estimate"]["expectedLoss"] == example["estimate"]["expectedLoss"]
    assert [c["premium"] for c in review["estimate"]["covers"]] == example["estimate"]["premiums"]
    assert review["mattersMost"]


async def test_a_refusal_names_what_is_valid(server: Any, tmp_path: Path) -> None:
    case = (await _call(server, "wizard_start", {"wizard": "cyber", "name": "x", "folder": str(tmp_path)}))["case"]
    answer = (await _call(server, "wizard_put", {"case": case, "values": [{"input": "client.revenu", "value": "1"}]}))["values"][0]
    assert answer["outcome"] == "rejected"
    assert "client.revenue" in answer["options"]
    with pytest.raises(Exception, match="BAD_PATH"):
        await server.call_tool("wizard_next", {"case": r"\\server\share\x.cyber.json"})
