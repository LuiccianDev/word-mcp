"""Tests for thread offloading of sync tools and preflight checks in tool_boundary."""

from __future__ import annotations

import ast
import asyncio
import importlib
import inspect
import threading
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from fastmcp.exceptions import ToolError

from word_mcp.server import create_server
from word_mcp.tools import document_tools, protection_tools
from word_mcp.validation import document_validators as dv
from word_mcp.validation.document_validators import (
    PathAccess,
    PathRule,
    tool_boundary,
    validate_docx_read,
)


TOOLS_DIR = Path(__file__).resolve().parents[1] / "src" / "word_mcp" / "tools"
TOOL_MODULES = (
    "batch_tools",
    "content_tools",
    "document_tools",
    "footnote_tools",
    "format_tools",
    "property_tools",
    "protection_tools",
)
BOUNDARY_DECORATORS = {
    "tool_boundary",
    "validate_docx_read",
    "validate_docx_write",
    "validate_docx_create",
    "validate_file_read",
    "validate_file_write",
}


def _create_sample_docx(path: Path, text: str = "Sample paragraph") -> Path:
    doc = Document()
    doc.add_heading("Title", level=1)
    doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _decorator_name(node: ast.expr) -> str | None:
    target = node.func if isinstance(node, ast.Call) else node
    if isinstance(target, ast.Name):
        return target.id
    if isinstance(target, ast.Attribute):
        return target.attr
    return None


def test_ast_no_blocking_async_tools_in_tools_package() -> None:
    """Every async def in src/word_mcp/tools/ must contain an await; decorated tools must be sync def."""
    blocking_async: list[str] = []
    decorated_sync_tools: list[tuple[str, str]] = []

    for path in sorted(TOOLS_DIR.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.AsyncFunctionDef):
                has_await = any(
                    isinstance(child, ast.Await) for child in ast.walk(node)
                )
                if not has_await:
                    blocking_async.append(f"{path.name}:{node.lineno}:{node.name}")
            elif isinstance(node, ast.FunctionDef) and path.stem in TOOL_MODULES:
                dec_names = {_decorator_name(d) for d in node.decorator_list}
                if dec_names & BOUNDARY_DECORATORS:
                    decorated_sync_tools.append((path.stem, node.name))

    assert blocking_async == []
    assert len(decorated_sync_tools) == 43

    for module_name, func_name in decorated_sync_tools:
        mod = importlib.import_module(f"word_mcp.tools.{module_name}")
        tool_fn = getattr(mod, func_name)
        assert inspect.iscoroutinefunction(tool_fn), (
            f"{module_name}.{func_name} must remain awaitable at its decorated entry point"
        )


async def test_tool_boundary_runs_preflight_and_sync_body_on_same_worker_thread(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """validate_path, Path.resolve, _fast_check_ooxml_zip, and sync tool body share one non-main worker thread."""
    doc_path = _create_sample_docx(tmp_path / "preflight.docx")
    main_thread_id = threading.get_ident()
    recorded: dict[str, int] = {}

    orig_validate_path = dv.validate_path
    orig_resolve = dv.resolve_sandboxed_path
    orig_fast_zip = dv._fast_check_ooxml_zip

    def spy_validate_path(*args: Any, **kwargs: Any) -> Path:
        recorded["validate_path"] = threading.get_ident()
        return orig_validate_path(*args, **kwargs)

    def spy_resolve(*args: Any, **kwargs: Any) -> Path:
        recorded["resolve_sandboxed_path"] = threading.get_ident()
        return orig_resolve(*args, **kwargs)

    def spy_fast_zip(path: Path) -> None:
        recorded["fast_check_ooxml_zip"] = threading.get_ident()
        return orig_fast_zip(path)

    monkeypatch.setattr(dv, "validate_path", spy_validate_path)
    monkeypatch.setattr(dv, "resolve_sandboxed_path", spy_resolve)
    monkeypatch.setattr(dv, "_fast_check_ooxml_zip", spy_fast_zip)

    @validate_docx_read("filename", check_ooxml=True)
    def read_tool(filename: str) -> dict[str, Any]:
        recorded["tool_body"] = threading.get_ident()
        return {"status": "success", "filename": filename}

    assert inspect.iscoroutinefunction(read_tool)
    result = await read_tool(str(doc_path))

    assert result["status"] == "success"
    assert set(recorded) == {
        "validate_path",
        "resolve_sandboxed_path",
        "fast_check_ooxml_zip",
        "tool_body",
    }
    assert all(tid != main_thread_id for tid in recorded.values())
    assert len(set(recorded.values())) == 1


async def test_tool_boundary_async_tool_offloads_preflight_then_awaits_on_loop(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """An async def tool decorated with tool_boundary offloads _prepare_call before awaiting the body."""
    doc_path = _create_sample_docx(tmp_path / "async_tool.docx")
    main_thread_id = threading.get_ident()
    recorded: dict[str, int] = {}

    orig_validate_path = dv.validate_path

    def spy_validate_path(*args: Any, **kwargs: Any) -> Path:
        recorded["validate_path"] = threading.get_ident()
        return orig_validate_path(*args, **kwargs)

    monkeypatch.setattr(dv, "validate_path", spy_validate_path)

    @validate_docx_read("filename")
    async def async_tool(filename: str) -> dict[str, Any]:
        await asyncio.sleep(0)
        recorded["async_body"] = threading.get_ident()
        return {"status": "success", "filename": filename}

    result = await async_tool(str(doc_path))
    assert result["status"] == "success"
    assert recorded["validate_path"] != main_thread_id
    assert recorded["async_body"] == main_thread_id


def test_tool_boundary_offload_opt_out_stays_synchronous(tmp_path: Path) -> None:
    """Setting offload_to_thread=False preserves synchronous wrapping on the caller thread."""
    doc_path = _create_sample_docx(tmp_path / "sync_helper.docx")
    caller_thread_id = threading.get_ident()
    seen_thread_id: int | None = None

    @tool_boundary(
        {"filename": PathRule(PathAccess.DOCX_READ)},
        operation="sync helper",
        offload_to_thread=False,
    )
    def sync_helper(filename: str) -> dict[str, Any]:
        nonlocal seen_thread_id
        seen_thread_id = threading.get_ident()
        return {"status": "success", "filename": filename}

    assert not inspect.iscoroutinefunction(sync_helper)
    result = sync_helper(str(doc_path))
    assert result["status"] == "success"
    assert seen_thread_id == caller_thread_id


async def test_tool_boundary_offloaded_preserves_tool_error_and_operation_error(
    tmp_path: Path,
) -> None:
    """ToolError re-raises and regular exceptions map to OperationError across worker threads."""
    doc_path = _create_sample_docx(tmp_path / "errors.docx")

    @validate_docx_read("filename")
    def raises_tool_error(filename: str) -> dict[str, Any]:
        raise ToolError(f"tool error for {filename}")

    @validate_docx_read("filename")
    def raises_value_error(filename: str) -> dict[str, Any]:
        raise ValueError("invalid argument")

    with pytest.raises(ToolError, match="tool error for"):
        await raises_tool_error(str(doc_path))

    err_result = await raises_value_error(str(doc_path))
    assert err_result["status"] == "error"
    assert err_result["error_type"] == "validation"
    assert err_result["recoverable"] is True
    assert "invalid argument" in err_result["message"]


async def test_lightweight_reads_complete_while_convert_to_pdf_blocks_in_worker(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """get_document_outline and list_available_documents complete while convert_to_pdf is blocked."""
    slow_doc = _create_sample_docx(tmp_path / "slow.docx", "Slow export document")
    fast_doc = _create_sample_docx(tmp_path / "fast.docx", "Fast read document")
    started = threading.Event()
    release = threading.Event()

    def slow_convert(filename: str, output_filename: str | None = None) -> str:
        started.set()
        assert release.wait(timeout=5.0)
        return output_filename or str(Path(filename).with_suffix(".pdf"))

    monkeypatch.setattr(document_tools, "core_convert_to_pdf", slow_convert)

    pdf_task = asyncio.create_task(document_tools.convert_to_pdf(str(slow_doc)))
    try:
        for _ in range(200):
            if started.is_set():
                break
            await asyncio.sleep(0.01)
        assert started.is_set(), "convert_to_pdf worker did not start in time"
        assert not pdf_task.done()

        outline_res, list_res = await asyncio.wait_for(
            asyncio.gather(
                document_tools.get_document_outline(str(fast_doc)),
                document_tools.list_available_documents(str(tmp_path)),
            ),
            timeout=2.0,
        )
        assert not pdf_task.done()
        assert "paragraphs" in outline_res
        assert list_res["status"] == "success"
        assert list_res["pagination"]["total"] == 2
    finally:
        release.set()

    pdf_res = await asyncio.wait_for(pdf_task, timeout=2.0)
    assert pdf_res["status"] == "success"


async def test_compound_mode_read_completes_while_protect_document_blocks_in_worker(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """In compound mode, word_document info completes while word_protection protect is blocked."""
    slow_doc = _create_sample_docx(tmp_path / "protected.docx", "Sensitive content")
    fast_doc = _create_sample_docx(tmp_path / "info.docx", "Readable content")
    started = threading.Event()
    release = threading.Event()

    def slow_protect(filename: str, password: str) -> dict[str, Any]:
        started.set()
        assert release.wait(timeout=5.0)
        return {"message": f"Protected {filename}"}

    monkeypatch.setattr(protection_tools, "core_protect_document", slow_protect)
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()

    protect_task = asyncio.create_task(
        server.call_tool(
            "word_protection",
            {
                "action": "protect",
                "params": {"filename": str(slow_doc), "password": "secret"},
            },
        )
    )
    try:
        for _ in range(200):
            if started.is_set():
                break
            await asyncio.sleep(0.01)
        assert started.is_set(), "protect_document worker did not start in time"
        assert not protect_task.done()

        info_res = await asyncio.wait_for(
            server.call_tool(
                "word_document",
                {"action": "info", "params": {"filename": str(fast_doc)}},
            ),
            timeout=2.0,
        )
        assert not protect_task.done()
        payload = info_res.structured_content
        assert payload is not None
        assert payload["status"] == "success"
    finally:
        release.set()

    protect_res = await asyncio.wait_for(protect_task, timeout=2.0)
    assert protect_res.structured_content is not None
    assert protect_res.structured_content["status"] == "success"
