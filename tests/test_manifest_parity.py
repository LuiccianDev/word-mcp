"""The MCPB manifest and ToolAnnotations must match the live server surface."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

from word_mcp.server import create_server


ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "manifest.json"

REQUIRED_DESTRUCTIVE_COMPOUND_TOOLS = {
    "build_document",
    "create_from_markdown",
    "word_document",
    "word_content",
    "word_protection",
    "word_footnote",
}

REQUIRED_DESTRUCTIVE_FULL_TOOLS = {
    "build_document",
    "create_from_markdown",
    "create_document",
    "copy_document",
    "merge_documents",
    "delete_paragraph",
    "search_and_replace",
    "batch_edit_document",
    "protect_document",
    "convert_footnotes_to_endnotes_in_document",
}


def _manifest() -> dict[str, Any]:
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def _apply_manifest_env(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    env = _manifest()["server"]["mcp_config"].get("env", {})
    for key, value in env.items():
        resolved = str(value).replace("${user_config:directory}", str(tmp_path))
        monkeypatch.setenv(key, resolved)


def _assert_annotations_complete(
    tools: list[Any], required_destructive: set[str]
) -> None:
    by_name = {tool.name: tool for tool in tools}
    for name, tool in by_name.items():
        ann = tool.annotations
        assert ann is not None, f"{name} is missing ToolAnnotations"
        assert isinstance(ann.read_only_hint, bool), f"{name} missing readOnlyHint"
        assert isinstance(ann.destructive_hint, bool), f"{name} missing destructiveHint"
        assert isinstance(ann.idempotent_hint, bool), f"{name} missing idempotentHint"
        assert ann.open_world_hint is False, f"{name} must set openWorldHint=false"

    for name in sorted(required_destructive):
        assert name in by_name, f"expected tool {name} not registered"
        assert by_name[name].annotations.destructive_hint is True, (
            f"{name} must set destructiveHint=true"
        )


@pytest.mark.asyncio
async def test_manifest_tool_list_matches_runtime_server(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    _apply_manifest_env(monkeypatch, tmp_path)
    server = create_server()
    runtime_tools = await server.list_tools()

    manifest_tools = _manifest()["tools"]
    manifest_names = [tool["name"] for tool in manifest_tools]
    runtime_names = [tool.name for tool in runtime_tools]

    assert len(manifest_names) == len(set(manifest_names)) == 9
    assert manifest_names == runtime_names

    manifest_descriptions = {
        tool["name"]: tool["description"] for tool in manifest_tools
    }
    runtime_descriptions = {tool.name: tool.description for tool in runtime_tools}
    assert manifest_descriptions == runtime_descriptions


def test_manifest_tool_sections_cover_all_manifest_tools() -> None:
    manifest = _manifest()
    manifest_names = [tool["name"] for tool in manifest["tools"]]
    sections = manifest["_meta"]["com.luicciandev.word_mcp"]["tool_sections"]
    section_names = [name for group in sections.values() for name in group]

    assert len(section_names) == len(set(section_names)) == len(manifest_names)
    assert set(section_names) == set(manifest_names)
    for single_pass_tool in (
        "build_document",
        "create_from_markdown",
        "batch_add_content",
    ):
        assert single_pass_tool in section_names


@pytest.mark.asyncio
async def test_compound_mode_tool_annotations_complete(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    _apply_manifest_env(monkeypatch, tmp_path)
    tools = await create_server().list_tools()
    assert len(tools) == 9
    _assert_annotations_complete(tools, REQUIRED_DESTRUCTIVE_COMPOUND_TOOLS)


@pytest.mark.asyncio
async def test_full_mode_tool_annotations_complete(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    tools = await create_server().list_tools()
    assert len(tools) == 43
    _assert_annotations_complete(tools, REQUIRED_DESTRUCTIVE_FULL_TOOLS)


def test_manifest_uses_console_entry_point() -> None:
    config = _manifest()["server"]["mcp_config"]
    assert "luiccian-word-mcp" in config["args"]
    assert all("server.py" not in argument for argument in config["args"])


def test_manifest_entry_point_is_module_entry() -> None:
    assert _manifest()["server"]["entry_point"] == "src/word_mcp/__main__.py"


def test_manifest_signature_description_is_accurate() -> None:
    tools = {tool["name"]: tool["description"] for tool in _manifest()["tools"]}
    assert "marker" in tools["word_protection"].lower()
