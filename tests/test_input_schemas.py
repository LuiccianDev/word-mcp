"""Tests for typed Pydantic MCP input schemas, derived compound help, and pre-open validation."""

from __future__ import annotations

from pathlib import Path
from typing import Any
from unittest.mock import patch

import pytest
from docx import Document
from fastmcp.exceptions import (
    ToolError,
    ValidationError as FastMCPValidationError,
)

from word_mcp.core import (
    batch as core_batch,
    document as core_document,
    footnotes as core_footnotes,
    presets as core_presets,
    tables as core_tables,
)
from word_mcp.models import input_models
from word_mcp.server import create_server
from word_mcp.tools import compound_tools, footnote_tools


def _collect_enums(node: Any) -> list[list[Any]]:
    """Recursively collect all JSON Schema `enum` arrays inside a parameter schema."""
    found: list[list[Any]] = []
    if isinstance(node, dict):
        if "enum" in node and isinstance(node["enum"], list):
            found.append(node["enum"])
        for value in node.values():
            found.extend(_collect_enums(value))
    elif isinstance(node, list):
        for item in node:
            found.extend(_collect_enums(item))
    return found


def _has_recursive_ref_cycle(schema: dict[str, Any]) -> bool:
    """Return True if any $defs entry references itself directly or transitively."""
    defs = schema.get("$defs")
    if not isinstance(defs, dict):
        return False

    def _refs_in(node: Any) -> set[str]:
        refs: set[str] = set()
        if isinstance(node, dict):
            ref = node.get("$ref")
            if isinstance(ref, str) and ref.startswith("#/$defs/"):
                refs.add(ref.removeprefix("#/$defs/"))
            for value in node.values():
                refs.update(_refs_in(value))
        elif isinstance(node, list):
            for item in node:
                refs.update(_refs_in(item))
        return refs

    graph = {name: _refs_in(defn) for name, defn in defs.items()}
    visiting: set[str] = set()
    visited: set[str] = set()

    def _dfs(node: str) -> bool:
        if node in visiting:
            return True
        if node in visited:
            return False
        visiting.add(node)
        for nxt in graph.get(node, ()):
            if _dfs(nxt):
                return True
        visiting.remove(node)
        visited.add(node)
        return False

    return any(_dfs(name) for name in graph)


def test_input_model_limits_match_core_constants() -> None:
    """Ensure decoupled numeric limits in input_models stay identical to core/."""
    assert input_models.MAX_BATCH_ELEMENTS == core_batch.MAX_BATCH_ELEMENTS
    assert input_models.MAX_LIST_DEPTH == core_batch.MAX_LIST_DEPTH
    assert input_models.MAX_READ_RANGE_CHARS == core_document.MAX_READ_RANGE_CHARS
    assert (
        input_models.MAX_FOOTNOTE_START_NUMBER
        == core_footnotes.MAX_FOOTNOTE_START_NUMBER
    )
    assert input_models.MAX_TABLE_ROWS == core_tables.MAX_TABLE_ROWS
    assert input_models.MAX_TABLE_COLS == core_tables.MAX_TABLE_COLS
    assert input_models.MAX_TABLE_ROW_LIMIT == core_tables.MAX_TABLE_ROW_LIMIT


@pytest.mark.asyncio
@pytest.mark.parametrize("mode,expected_tool_count", [("compound", 9), ("full", 43)])
async def test_all_parameters_have_descriptions_in_both_modes(
    monkeypatch: pytest.MonkeyPatch, mode: str, expected_tool_count: int
) -> None:
    """100% of parameters in inputSchema must expose a non-empty description."""
    monkeypatch.setenv("WORD_MCP_TOOLS", mode)
    server = create_server()
    tools = await server.list_tools()
    assert len(tools) == expected_tool_count

    missing_descriptions: list[str] = []
    param_count = 0
    for tool in tools:
        props = tool.parameters.get("properties", {})
        for param_name, param_schema in props.items():
            param_count += 1
            if not param_schema.get("description"):
                missing_descriptions.append(f"{tool.name}.{param_name}")

    assert param_count > 0
    assert missing_descriptions == []


@pytest.mark.asyncio
async def test_compound_tools_expose_action_enum_with_help(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Each compound domain tool must expose exact action enum values plus 'help'."""
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    tools = {tool.name: tool.parameters for tool in await server.list_tools()}

    for spec in compound_tools._GROUP_SPECS:
        schema = tools[spec.name]
        action_prop = schema["properties"]["action"]
        expected_actions = list(spec.actions.keys()) + ["help"]
        assert action_prop.get("enum") == expected_actions
        assert action_prop.get("description")
        assert schema["properties"]["params"].get("description")
        assert "action" in schema.get("required", [])


@pytest.mark.asyncio
async def test_batch_tools_require_filename_and_expose_typed_schemas(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """build_document, create_from_markdown, and batch_add_content require filename and expose typed models."""
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    tools = {tool.name: tool.parameters for tool in await server.list_tools()}

    for name in ("build_document", "create_from_markdown", "batch_add_content"):
        schema = tools[name]
        assert "filename" in schema.get("required", [])
        assert "file_path" not in schema["properties"]
        assert not _has_recursive_ref_cycle(schema)

    bd = tools["build_document"]
    preset_enums = _collect_enums(bd["properties"]["preset"])
    assert preset_enums == [list(core_presets.PRESETS.keys())]

    page_size_enums = _collect_enums(bd["properties"]["page_size"])
    assert page_size_enums == [list(core_presets.PAGE_SIZES.keys())]

    orientation_enums = _collect_enums(bd["properties"]["orientation"])
    assert orientation_enums == [["portrait", "landscape"]]

    # Margins schema must expose typed top/bottom/left/right numeric fields
    margins_schema = bd["properties"]["margins"]
    margins_text = str(margins_schema)
    for side in ("top", "bottom", "left", "right"):
        assert side in margins_text

    # Elements schema must expose all 11 supported element types via discriminator
    elements_schema = bd["properties"]["elements"]
    elements_text = str(elements_schema)
    for elem_type in core_batch.SUPPORTED_ELEMENT_TYPES:
        assert elem_type in elements_text


@pytest.mark.asyncio
async def test_full_mode_closed_enums_and_typed_table_data(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Full mode exposes closed-domain enums and typed add_table.data cells."""
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    server = create_server()
    tools = {tool.name: tool.parameters for tool in await server.list_tools()}

    assert _collect_enums(tools["format_table"]["properties"]["border_style"]) == [
        ["none", "single", "double", "thick"]
    ]
    assert _collect_enums(
        tools["customize_footnote_style"]["properties"]["numbering_format"]
    ) == [list(core_footnotes.VALID_NUMBERING_FORMATS)]
    assert _collect_enums(
        tools["get_document_info"]["properties"]["response_format"]
    ) == [["markdown", "json"]]
    assert _collect_enums(tools["set_page_layout"]["properties"]["orientation"]) == [
        ["portrait", "landscape"]
    ]
    assert _collect_enums(tools["set_page_layout"]["properties"]["page_size"]) == [
        list(core_presets.PAGE_SIZES.keys())
    ]

    # add_table.data must not contain untyped items: {}
    data_schema = tools["add_table"]["properties"]["data"]
    non_null_data = [b for b in data_schema["anyOf"] if b.get("type") != "null"][0]
    cell_schema = non_null_data["items"]["items"]
    assert cell_schema != {}
    assert "anyOf" in cell_schema


@pytest.mark.asyncio
async def test_compound_help_derives_descriptions_enums_bounds_and_nested_schemas(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """action='help' returns descriptions, enums, bounds, and discriminated subschemas."""
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()

    content_help = (
        await server.call_tool(
            "word_content", {"action": "help", "params": {"action": "batch_edit"}}
        )
    ).structured_content
    assert content_help is not None
    ops_meta = content_help["required"]["operations"]
    assert ops_meta["description"]
    assert ops_meta["minItems"] == 1
    assert ops_meta["items"]["discriminator"]["propertyName"] == "op"
    assert set(ops_meta["items"]["discriminator"]["mapping"].keys()) == {
        "replace_text",
        "replace_paragraph",
        "delete_paragraph",
        "insert_after_paragraph",
    }
    assert "ReplaceTextOp" in ops_meta["$defs"]
    assert "FieldInfo" not in ops_meta["type"]

    footnote_help = (
        await server.call_tool(
            "word_footnote",
            {"action": "help", "params": {"action": "customize_style"}},
        )
    ).structured_content
    assert footnote_help is not None
    num_fmt = footnote_help["optional"]["numbering_format"]
    assert num_fmt["enum"] == list(core_footnotes.VALID_NUMBERING_FORMATS)
    assert num_fmt["description"]
    start_num = footnote_help["optional"]["start_number"]
    assert start_num["minimum"] == 1
    assert start_num["maximum"] == core_footnotes.MAX_FOOTNOTE_START_NUMBER


@pytest.mark.asyncio
async def test_invalid_inputs_rejected_before_opening_or_modifying_docx(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Invalid numbering_format, preset, or malformed elements fail before document_context opens a file."""
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "protected_from_bad_input.docx"
    Document().save(doc_path)
    server = create_server()

    with patch("word_mcp.core.document_context.Document") as mock_doc:
        # 1. Invalid numbering_format via compound MCP call (canonical OperationError payload)
        bad_fn_result = await server.call_tool(
            "word_footnote",
            {
                "action": "customize_style",
                "params": {
                    "filename": str(doc_path),
                    "numbering_format": "roman_upper",
                },
            },
        )
        assert bad_fn_result.structured_content is not None
        assert bad_fn_result.structured_content["status"] == "error"
        assert bad_fn_result.structured_content["error_type"] == "validation"
        mock_doc.assert_not_called()

        # 2. Invalid numbering_format via direct Python call (defense in depth)
        direct_bad = await footnote_tools.customize_footnote_style(
            str(doc_path),
            numbering_format="invalid_fmt",  # type: ignore[arg-type]
        )
        assert direct_bad["status"] == "error"
        assert direct_bad["error_type"] == "validation"
        mock_doc.assert_not_called()

        # 3. Unknown preset in build_document via MCP call
        bad_preset = await server.call_tool(
            "build_document",
            {
                "filename": str(tmp_path / "never_created.docx"),
                "preset": "nonexistent_preset",
            },
        )
        assert bad_preset.structured_content is not None
        assert bad_preset.structured_content["status"] == "error"
        assert bad_preset.structured_content["error_type"] == "validation"
        assert not (tmp_path / "never_created.docx").exists()
        mock_doc.assert_not_called()

        # 4. Malformed element missing required keys in build_document
        bad_elem = await server.call_tool(
            "build_document",
            {
                "filename": str(tmp_path / "never_created_2.docx"),
                "elements": [{"type": "heading", "level": 1}],
            },
        )
        assert bad_elem.structured_content is not None
        assert bad_elem.structured_content["status"] == "error"
        assert bad_elem.structured_content["error_type"] == "validation"
        assert not (tmp_path / "never_created_2.docx").exists()
        mock_doc.assert_not_called()

        # 5. Malformed batch_edit operation missing required keys
        bad_batch_result = await server.call_tool(
            "word_content",
            {
                "action": "batch_edit",
                "params": {
                    "filename": str(doc_path),
                    "operations": [{"op": "replace_text", "new_text": "x"}],
                },
            },
        )
        assert bad_batch_result.structured_content is not None
        assert bad_batch_result.structured_content["status"] == "error"
        assert bad_batch_result.structured_content["error_type"] == "validation"
        mock_doc.assert_not_called()


def test_core_get_format_symbols_raises_on_unknown_format() -> None:
    """core.footnotes.get_format_symbols must reject unknown numbering formats."""
    from word_mcp.exception import ValidationError

    assert core_footnotes.get_format_symbols("1, 2, 3", 3) == ["1", "2", "3"]
    with pytest.raises(ValidationError, match="Invalid numbering_format"):
        core_footnotes.get_format_symbols("unknown", 3)
