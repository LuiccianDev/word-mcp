"""Contract between docs/TOOLS.md and the live MCP server in full and compound modes."""

from __future__ import annotations

import re
from pathlib import Path
from types import ModuleType

import pytest

from word_mcp.server import create_server
from word_mcp.tools.compound_tools import _GROUP_SPECS


ROOT = Path(__file__).resolve().parents[1]
DOC = ROOT / "docs" / "TOOLS.md"


def _signature_block(text: str, tool_name: str) -> str | None:
    marker = f"### `{tool_name}`\n\n```python\n"
    start = text.find(marker)
    if start == -1:
        return None
    start += len(marker)
    end = text.find("\n```", start)
    return text[start:end] if end != -1 else None


def _compound_table_block(text: str, sync_tools: ModuleType) -> str | None:
    pattern = re.compile(
        rf"{re.escape(sync_tools.COMPOUND_TABLE_START)}\n(.*?)\n{re.escape(sync_tools.COMPOUND_TABLE_END)}",
        re.DOTALL,
    )
    match = pattern.search(text)
    return match.group(1) if match else None


@pytest.mark.asyncio
async def test_full_mode_registers_forty_three_tools(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    tools = await create_server().list_tools()
    names = {tool.name for tool in tools}
    assert len(names) == 43
    assert {
        "read_document_range",
        "get_document_tables",
        "batch_edit_document",
    }.issubset(names)


@pytest.mark.asyncio
async def test_compound_actions_have_full_parity_with_full_mode(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    compound_names = {tool.name for tool in await create_server().list_tools()}
    assert len(compound_names) == 9

    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    full_names = {tool.name for tool in await create_server().list_tools()}

    direct_tools = {"build_document", "create_from_markdown", "batch_add_content"}
    dispatched_handlers = [
        handler.__name__ for spec in _GROUP_SPECS for handler in spec.actions.values()
    ]
    assert len(dispatched_handlers) == len(set(dispatched_handlers)) == 40
    assert direct_tools | set(dispatched_handlers) == full_names


@pytest.mark.asyncio
async def test_every_full_mode_tool_has_matching_signature_block(
    monkeypatch: pytest.MonkeyPatch,
    sync_tools: ModuleType,
    registered_tools: dict[str, object],
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    live_names = {tool.name for tool in await create_server().list_tools()}
    assert live_names == set(registered_tools)

    text = DOC.read_text(encoding="utf-8")
    missing = [
        name for name in sorted(live_names) if _signature_block(text, name) is None
    ]
    assert missing == []

    mismatched = {
        name: (sync_tools.canonical_signature(fn), _signature_block(text, name))
        for name, fn in registered_tools.items()
        if _signature_block(text, name) != sync_tools.canonical_signature(fn)
    }
    assert mismatched == {}


@pytest.mark.asyncio
async def test_compound_tools_table_matches_runtime(
    monkeypatch: pytest.MonkeyPatch, sync_tools: ModuleType
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    live_compound_names = [tool.name for tool in await create_server().list_tools()]
    assert len(live_compound_names) == 9

    text = DOC.read_text(encoding="utf-8")
    table = _compound_table_block(text, sync_tools)
    assert table is not None
    assert table == sync_tools.render_compound_tools_table()

    for tool_name in live_compound_names:
        assert f"| `{tool_name}` |" in table
    for spec in _GROUP_SPECS:
        for action_name in spec.actions:
            assert f"`{action_name}`" in table
