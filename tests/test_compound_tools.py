"""Tests for compound default tool mode and environment variable aliases."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from word_mcp.models.response_models import OperationError
from word_mcp.server import create_server
from word_mcp.utils.security import get_allowed_directories


EXPECTED_COMPOUND_TOOLS = {
    "build_document",
    "create_from_markdown",
    "batch_add_content",
    "word_document",
    "word_content",
    "word_format",
    "word_protection",
    "word_footnote",
    "word_property",
}


async def _tool_names(server: Any) -> set[str]:
    return {tool.name for tool in await server.list_tools()}


async def _call_tool(server: Any, name: str, arguments: dict[str, Any]) -> Any:
    result = await server.call_tool(name, arguments)
    if hasattr(result, "structured_content") and result.structured_content is not None:
        return result.structured_content
    return result


async def _call_tool_expect_validation_error(
    server: Any, name: str, arguments: dict[str, Any], expected_substring: str
) -> dict[str, Any]:
    result = await server.call_tool(name, arguments)
    assert result.is_error is True
    assert isinstance(result.structured_content, dict)
    payload = result.structured_content
    parsed = OperationError.model_validate(payload)
    assert parsed.status == "error"
    assert parsed.error_type == "validation"
    assert parsed.recoverable is False
    assert parsed.suggestion
    assert expected_substring in parsed.message
    return payload


@pytest.mark.asyncio
async def test_default_tool_mode_is_compound(monkeypatch: pytest.MonkeyPatch) -> None:
    from word_mcp.tools.register_tools import get_tool_mode

    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    assert get_tool_mode() == "compound"
    server = create_server()
    names = await _tool_names(server)
    assert names == EXPECTED_COMPOUND_TOOLS


@pytest.mark.asyncio
@pytest.mark.parametrize("mode", ["full", "granular"])
async def test_explicit_full_or_granular_mode(
    monkeypatch: pytest.MonkeyPatch, mode: str
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", mode)
    server = create_server()
    names = await _tool_names(server)
    assert len(names) == 43
    assert "create_document" in names
    assert "read_document_range" in names
    assert "get_document_tables" in names
    assert "batch_edit_document" in names
    assert "word_document" not in names


@pytest.mark.asyncio
async def test_compound_mode_registers_nine_tools(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    names = await _tool_names(server)
    assert names == EXPECTED_COMPOUND_TOOLS


@pytest.mark.asyncio
async def test_legacy_word_mcp_tool_mode_fallback_and_precedence(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOL_MODE", "granular")
    names = await _tool_names(create_server())
    assert len(names) == 43

    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    names = await _tool_names(create_server())
    assert names == EXPECTED_COMPOUND_TOOLS


def test_word_mcp_dirs_and_legacy_fallback(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    legacy_dir = tmp_path / "legacy"
    primary_dir = tmp_path / "primary"
    monkeypatch.delenv("WORD_MCP_DIRS", raising=False)
    monkeypatch.setenv("MCP_ALLOWED_DIRECTORIES", str(legacy_dir))
    assert get_allowed_directories() == [str(legacy_dir.resolve())]

    monkeypatch.setenv("WORD_MCP_DIRS", str(primary_dir))
    assert get_allowed_directories() == [str(primary_dir.resolve())]


def test_invalid_tool_mode_raises_value_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.setenv("WORD_MCP_TOOLS", "compact")
    with pytest.raises(ValueError, match="WORD_MCP_TOOLS"):
        create_server()

    monkeypatch.setenv("WORD_MCP_TOOLS", "invalid_mode")
    with pytest.raises(ValueError, match="WORD_MCP_TOOLS"):
        create_server()


@pytest.mark.asyncio
async def test_compound_unknown_action_raises_tool_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    await _call_tool_expect_validation_error(
        server, "word_document", {"action": "nonexistent"}, "Unknown action"
    )


@pytest.mark.asyncio
async def test_compound_unknown_param_raises_tool_error(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()
    await _call_tool_expect_validation_error(
        server,
        "word_document",
        {
            "action": "create",
            "params": {
                "filename": str(tmp_path / "typo.docx"),
                "titel": "Typo Title",
            },
        },
        "unknown parameter",
    )


@pytest.mark.asyncio
async def test_compound_missing_required_param_raises_tool_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    await _call_tool_expect_validation_error(
        server,
        "word_document",
        {"action": "create", "params": {}},
        "missing required parameter",
    )


@pytest.mark.asyncio
async def test_compound_end_to_end_document_workflow(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()
    doc_path = str(tmp_path / "compound_test.docx")

    created = await _call_tool(
        server,
        "word_document",
        {"action": "create", "params": {"filename": doc_path, "title": "Compound"}},
    )
    assert created["status"] == "success"

    heading = await _call_tool(
        server,
        "word_content",
        {
            "action": "add_heading",
            "params": {"filename": doc_path, "text": "Overview", "level": 1},
        },
    )
    assert heading["status"] == "success"

    para = await _call_tool(
        server,
        "word_content",
        {
            "action": "add_paragraph",
            "params": {
                "filename": doc_path,
                "text": "Generated via compound tool mode.",
            },
        },
    )
    assert para["status"] == "success"

    props = await _call_tool(
        server,
        "word_property",
        {
            "action": "set_properties",
            "params": {"file_path": doc_path, "author": "Word MCP"},
        },
    )
    assert props["status"] == "success"

    text_res = await _call_tool(
        server,
        "word_document",
        {"action": "text", "params": {"filename": doc_path}},
    )
    assert "Generated via compound tool mode." in text_res["text"]


@pytest.mark.asyncio
async def test_compound_unknown_action_suggests_close_match(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    await _call_tool_expect_validation_error(
        server,
        "word_document",
        {"action": "creat", "params": {}},
        "Did you mean 'create'",
    )


@pytest.mark.asyncio
async def test_compound_unknown_param_suggests_close_match(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    await _call_tool_expect_validation_error(
        server,
        "word_document",
        {"action": "info", "params": {"filname": "doc.docx"}},
        "Did you mean 'filename'",
    )


@pytest.mark.asyncio
async def test_compound_missing_required_param_lists_expected_signature(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    await _call_tool_expect_validation_error(
        server,
        "word_content",
        {"action": "add_heading", "params": {"filename": "doc.docx"}},
        "Required parameters:",
    )


@pytest.mark.asyncio
async def test_compound_type_mismatch_raises_clear_tool_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    await _call_tool_expect_validation_error(
        server,
        "word_content",
        {
            "action": "add_heading",
            "params": {"filename": "doc.docx", "text": "Hi", "level": "one"},
        },
        "Invalid type for 'level'",
    )


@pytest.mark.asyncio
async def test_compound_help_action_returns_action_schemas(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()
    overview = await _call_tool(server, "word_document", {"action": "help"})
    assert overview["tool"] == "word_document"
    assert "create" in overview["actions"]

    detail = await _call_tool(
        server,
        "word_document",
        {"action": "help", "params": {"action": "create"}},
    )
    assert detail["action"] == "create"
    assert "filename" in detail["required"]


@pytest.mark.asyncio
async def test_compound_coerces_valid_stringified_int_without_type_error(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()
    doc_path = str(tmp_path / "coerce_test.docx")
    await _call_tool(
        server, "word_document", {"action": "create", "params": {"filename": doc_path}}
    )
    res = await _call_tool(
        server,
        "word_content",
        {
            "action": "add_table",
            "params": {"filename": doc_path, "rows": "2", "cols": "2"},
        },
    )
    assert res["status"] == "success"


@pytest.mark.asyncio
async def test_compound_help_not_shadowed_by_domain_action() -> None:
    from word_mcp.tools.compound_tools import _dispatch

    async def fake_help() -> dict[str, str]:
        return {"shadowed": "yes"}

    result = await _dispatch("mock_group", {"help": fake_help}, "help", None)
    assert "actions" in result
    assert "shadowed" not in result


@pytest.mark.asyncio
async def test_compound_word_document_read_range(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()
    doc_path = str(tmp_path / "range_compound.docx")
    await _call_tool(
        server,
        "build_document",
        {
            "filename": doc_path,
            "elements": [
                {"type": "heading", "text": "Overview", "level": 1},
                {"type": "paragraph", "text": "Summary body."},
                {"type": "heading", "text": "Next", "level": 1},
                {"type": "paragraph", "text": "Next body."},
            ],
        },
    )
    help_res = await _call_tool(
        server,
        "word_document",
        {"action": "help", "params": {"action": "read_range"}},
    )
    assert help_res["action"] == "read_range"
    res = await _call_tool(
        server,
        "word_document",
        {
            "action": "read_range",
            "params": {"filename": doc_path, "section_heading": "Overview"},
        },
    )
    assert res["status"] == "success"
    assert [p["text"] for p in res["paragraphs"]] == ["Overview", "Summary body."]


@pytest.mark.asyncio
async def test_compound_word_document_get_tables(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()
    doc_path = str(tmp_path / "tables_compound.docx")
    await _call_tool(
        server,
        "build_document",
        {
            "filename": doc_path,
            "elements": [
                {"type": "table", "headers": ["ColA", "ColB"], "rows": [["1", "2"]]}
            ],
        },
    )
    res = await _call_tool(
        server,
        "word_document",
        {
            "action": "get_tables",
            "params": {"filename": doc_path, "include_rows": True},
        },
    )
    assert res["status"] == "success"
    assert res["total_tables"] == 1
    assert res["tables"][0]["headers"] == ["ColA", "ColB"]


@pytest.mark.asyncio
async def test_compound_word_content_batch_edit(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()
    doc_path = str(tmp_path / "batch_edit_compound.docx")
    await _call_tool(
        server,
        "build_document",
        {
            "filename": doc_path,
            "elements": [
                {"type": "paragraph", "text": "Hello old world"},
                {"type": "paragraph", "text": "Second line"},
            ],
        },
    )
    res = await _call_tool(
        server,
        "word_content",
        {
            "action": "batch_edit",
            "params": {
                "filename": doc_path,
                "operations": [
                    {"op": "replace_text", "old_text": "old", "new_text": "new"},
                    {
                        "op": "replace_paragraph",
                        "paragraph_index": 1,
                        "text": "Updated",
                    },
                ],
            },
        },
    )
    assert res["status"] == "success"
    assert res["applied_count"] == 2


@pytest.mark.asyncio
async def test_compound_word_document_exposes_outline_and_text_pagination(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    server = create_server()

    help_res = await _call_tool(server, "word_document", {"action": "help"})
    outline_opt = help_res["actions"]["outline"]["optional"]
    assert set(outline_opt) >= {"max_paragraphs", "offset", "headings_only"}
    assert outline_opt["max_paragraphs"]["default"] == 100
    assert outline_opt["offset"]["default"] == 0
    assert outline_opt["headings_only"]["default"] is False

    text_opt = help_res["actions"]["text"]["optional"]
    assert set(text_opt) >= {"max_chars", "offset"}
    assert text_opt["max_chars"]["default"] == 20000
    assert text_opt["offset"]["default"] == 0

    doc_path = str(tmp_path / "compound_paginated.docx")
    await _call_tool(
        server,
        "build_document",
        {
            "filename": doc_path,
            "elements": [
                {"type": "heading", "text": "Chapter 1", "level": 1},
                {"type": "paragraph", "text": "Body text one."},
                {"type": "heading", "text": "Chapter 2", "level": 1},
                {"type": "paragraph", "text": "Body text two."},
            ],
        },
    )

    outline_res = await _call_tool(
        server,
        "word_document",
        {
            "action": "outline",
            "params": {
                "filename": doc_path,
                "headings_only": True,
                "max_paragraphs": 1,
            },
        },
    )
    assert [p["text"] for p in outline_res["paragraphs"]] == ["Chapter 1"]
    assert outline_res["total_paragraphs"] == 2
    assert outline_res["truncated"] is True
    assert outline_res["next_offset"] == 1

    text_res = await _call_tool(
        server,
        "word_document",
        {
            "action": "text",
            "params": {"filename": doc_path, "max_chars": 10, "offset": 0},
        },
    )
    assert text_res["status"] == "success"
    assert text_res["returned_chars"] == 10
    assert text_res["truncated"] is True
    assert text_res["next_offset"] == 10
