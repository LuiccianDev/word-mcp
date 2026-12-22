"""MCP client contract tests for unified isError=True and OperationError payloads."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from fastmcp import Client
from fastmcp.exceptions import ToolError

from word_mcp.models.response_models import OperationError
from word_mcp.server import create_server
from word_mcp.tools import document_tools


def _assert_mcp_operation_error(
    result: Any,
    *,
    error_type: str,
    recoverable: bool,
) -> OperationError:
    """Assert CallToolResult has is_error=True, OperationError structured_content, and matching JSON content."""
    assert result.is_error is True
    assert isinstance(result.structured_content, dict)

    parsed = OperationError.model_validate(result.structured_content)
    assert parsed.status == "error"
    assert parsed.error_type == error_type
    assert parsed.recoverable is recoverable
    assert parsed.message
    assert parsed.suggestion

    assert result.content, "Error result must include serialized JSON text content"
    text_block = result.content[0]
    assert hasattr(text_block, "text")
    content_json = json.loads(text_block.text)
    assert content_json == result.structured_content
    assert "Traceback (most recent call last)" not in parsed.message
    if parsed.details is not None:
        assert "Traceback (most recent call last)" not in json.dumps(parsed.details)
    return parsed


@pytest.mark.asyncio
@pytest.mark.parametrize("mode", ["compound", "full"])
async def test_mcp_file_security_and_business_validation_errors(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, mode: str
) -> None:
    allowed_dir = tmp_path / "allowed"
    allowed_dir.mkdir()
    doc_path = allowed_dir / "valid.docx"
    Document().save(doc_path)

    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))
    monkeypatch.setenv("WORD_MCP_TOOLS", mode)
    monkeypatch.delenv("WORD_MCP_DEV_MODE", raising=False)
    server = create_server()

    async with Client(server) as client:
        # 1. Security violation (path outside WORD_MCP_DIRS)
        if mode == "compound":
            sec_res = await client.call_tool(
                "word_document",
                {"action": "text", "params": {"filename": "/etc/passwd"}},
                raise_on_error=False,
            )
        else:
            sec_res = await client.call_tool(
                "get_document_text",
                {"filename": "/etc/passwd"},
                raise_on_error=False,
            )
        _assert_mcp_operation_error(
            sec_res, error_type="security_violation", recoverable=False
        )

        # 2. Missing file inside allowed dir
        missing = str(allowed_dir / "missing.docx")
        if mode == "compound":
            missing_res = await client.call_tool(
                "word_document",
                {"action": "text", "params": {"filename": missing}},
                raise_on_error=False,
            )
        else:
            missing_res = await client.call_tool(
                "get_document_text",
                {"filename": missing},
                raise_on_error=False,
            )
        _assert_mcp_operation_error(
            missing_res, error_type="file_not_found", recoverable=False
        )

        # 3. Business validation error (invalid heading level=99)
        if mode == "compound":
            val_res = await client.call_tool(
                "word_content",
                {
                    "action": "add_heading",
                    "params": {"filename": str(doc_path), "text": "Bad", "level": 99},
                },
                raise_on_error=False,
            )
        else:
            val_res = await client.call_tool(
                "add_heading",
                {"filename": str(doc_path), "text": "Bad", "level": 99},
                raise_on_error=False,
            )
        _assert_mcp_operation_error(val_res, error_type="validation", recoverable=False)

        # 4. Successful call preserves is_error=False and normal payload
        if mode == "compound":
            ok_res = await client.call_tool(
                "word_content",
                {
                    "action": "add_heading",
                    "params": {"filename": str(doc_path), "text": "Good", "level": 1},
                },
                raise_on_error=False,
            )
        else:
            ok_res = await client.call_tool(
                "add_heading",
                {"filename": str(doc_path), "text": "Good", "level": 1},
                raise_on_error=False,
            )
        assert ok_res.is_error is False
        assert isinstance(ok_res.structured_content, dict)
        assert ok_res.structured_content["status"] == "success"


@pytest.mark.asyncio
async def test_mcp_compound_dispatch_errors_return_structured_operation_error(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()

    async with Client(server) as client:
        # Unknown action
        res_unknown = await client.call_tool(
            "word_document", {"action": "nonexistent"}, raise_on_error=False
        )
        err = _assert_mcp_operation_error(
            res_unknown, error_type="validation", recoverable=False
        )
        assert "Unknown action" in err.message

        # Missing required parameter
        res_missing = await client.call_tool(
            "word_document", {"action": "create", "params": {}}, raise_on_error=False
        )
        err = _assert_mcp_operation_error(
            res_missing, error_type="validation", recoverable=False
        )
        assert "missing required parameter" in err.message

        # Unknown parameter
        res_bad_param = await client.call_tool(
            "word_document",
            {"action": "info", "params": {"filname": "doc.docx"}},
            raise_on_error=False,
        )
        err = _assert_mcp_operation_error(
            res_bad_param, error_type="validation", recoverable=False
        )
        assert "unknown parameter" in err.message

        # Invalid parameter type
        res_bad_type = await client.call_tool(
            "word_content",
            {
                "action": "add_heading",
                "params": {"filename": "doc.docx", "text": "Hi", "level": "not-int"},
            },
            raise_on_error=False,
        )
        err = _assert_mcp_operation_error(
            res_bad_type, error_type="validation", recoverable=False
        )
        assert "Invalid type for 'level'" in err.message

        # Invalid help action filter
        res_help_bad = await client.call_tool(
            "word_document",
            {"action": "help", "params": {"action": "nope"}},
            raise_on_error=False,
        )
        _assert_mcp_operation_error(
            res_help_bad, error_type="validation", recoverable=False
        )

        # Invalid help actions list
        res_help_list = await client.call_tool(
            "word_document",
            {"action": "help", "params": {"actions": []}},
            raise_on_error=False,
        )
        _assert_mcp_operation_error(
            res_help_list, error_type="validation", recoverable=False
        )


@pytest.mark.asyncio
@pytest.mark.parametrize("mode", ["compound", "full"])
async def test_mcp_fastmcp_pydantic_schema_validation_errors(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, mode: str
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    monkeypatch.setenv("WORD_MCP_TOOLS", mode)
    server = create_server()

    async with Client(server) as client:
        if mode == "compound":
            # Wrong type for `params` (FastMCP Pydantic schema expects dict | None)
            res = await client.call_tool(
                "word_document",
                {"action": "info", "params": "not-a-dict"},
                raise_on_error=False,
            )
        else:
            # Wrong type for `level` (FastMCP Pydantic schema expects int)
            res = await client.call_tool(
                "add_heading",
                {"filename": "doc.docx", "text": "Title", "level": "not-an-int"},
                raise_on_error=False,
            )
        _assert_mcp_operation_error(res, error_type="validation", recoverable=False)

        # Unknown tool name also produces is_error=True with OperationError
        unknown_tool_res = await client.call_tool(
            "nonexistent_tool", {}, raise_on_error=False
        )
        _assert_mcp_operation_error(
            unknown_tool_res, error_type="validation", recoverable=False
        )


@pytest.mark.asyncio
async def test_mcp_client_raise_on_error_true_raises_tool_error(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    server = create_server()

    async with Client(server) as client:
        with pytest.raises(ToolError):
            await client.call_tool(
                "get_document_text",
                {"filename": str(tmp_path / "does_not_exist.docx")},
                raise_on_error=True,
            )


@pytest.mark.asyncio
async def test_direct_python_tool_call_still_returns_operation_error_dict(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    res = await document_tools.get_document_text(str(tmp_path / "missing.docx"))
    assert isinstance(res, dict)
    parsed = OperationError.model_validate(res)
    assert parsed.status == "error"
    assert parsed.error_type == "file_not_found"
    assert parsed.recoverable is False
