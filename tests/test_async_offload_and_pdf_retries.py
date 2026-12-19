"""Tests for tool_boundary thread offloading and bounded PDF conversion retries."""

from __future__ import annotations

import asyncio
import inspect
import os
import subprocess
import sys
import threading
import time
from collections.abc import Awaitable
from pathlib import Path
from types import SimpleNamespace
from typing import Any
from unittest.mock import Mock, patch

import pytest
from docx import Document
from fastmcp.exceptions import ToolError

from word_mcp.core.document import core_convert_to_pdf
from word_mcp.exception import DocumentProcessingError
from word_mcp.tools import document_tools
from word_mcp.validation import document_validators as dv


async def _measure_event_loop_lag(
    coro: Awaitable[Any], *, interval_s: float = 0.005
) -> tuple[Any, float, int]:
    """Run coro while measuring max asyncio event-loop heartbeat lag in milliseconds."""
    stop = asyncio.Event()
    max_lag_ms = 0.0
    ticks = 0

    async def _heartbeat() -> None:
        nonlocal max_lag_ms, ticks
        loop = asyncio.get_running_loop()
        while not stop.is_set():
            scheduled = loop.time() + interval_s
            await asyncio.sleep(interval_s)
            lag_ms = max(0.0, (loop.time() - scheduled) * 1000.0)
            if lag_ms > max_lag_ms:
                max_lag_ms = lag_ms
            ticks += 1

    monitor = asyncio.create_task(_heartbeat())
    try:
        result = await coro
    finally:
        stop.set()
        await monitor
    return result, max_lag_ms, ticks


async def test_get_document_outline_large_doc_keeps_event_loop_responsive(
    tmp_path: Path,
) -> None:
    """Parsing a 2000-paragraph .docx must not stall the asyncio event loop."""
    doc_path = tmp_path / "large_outline.docx"
    doc = Document()
    for i in range(2000):
        if i % 100 == 0:
            doc.add_heading(f"Section {i // 100}", level=1)
        else:
            doc.add_paragraph(
                f"Paragraph {i}: benchmark body content for async offload verification."
            )
    doc.save(str(doc_path))

    result, max_lag_ms, ticks = await _measure_event_loop_lag(
        document_tools.get_document_outline(str(doc_path))
    )

    assert "paragraphs" in result
    assert len(result["paragraphs"]) == 2000
    assert ticks > 0
    assert max_lag_ms < 50.0, (
        f"Event loop blocked for {max_lag_ms:.1f} ms (expected < 50 ms)"
    )


async def test_list_available_documents_many_files_keeps_event_loop_responsive(
    tmp_path: Path,
) -> None:
    """Scanning 500 .docx files must not stall the asyncio event loop."""
    for i in range(500):
        (tmp_path / f"doc_{i:04d}.docx").write_bytes(b"placeholder")

    result, max_lag_ms, ticks = await _measure_event_loop_lag(
        document_tools.list_available_documents(directory=str(tmp_path))
    )

    assert result["status"] == "success"
    assert result["pagination"]["total"] == 500
    assert ticks > 0
    assert max_lag_ms < 50.0, (
        f"Event loop blocked for {max_lag_ms:.1f} ms (expected < 50 ms)"
    )


async def test_tool_boundary_offloads_sync_prepare_and_handler(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Sync handlers run both _prepare_call and their body off the event-loop thread."""
    doc_path = tmp_path / "sync_offload.docx"
    Document().save(str(doc_path))

    loop_thread = threading.get_ident()
    observed: dict[str, int] = {}

    orig_fast_check = dv._fast_check_ooxml_zip

    def _recording_fast_check(path: Path) -> None:
        observed["preflight_thread"] = threading.get_ident()
        orig_fast_check(path)

    monkeypatch.setattr(dv, "_fast_check_ooxml_zip", _recording_fast_check)

    @dv.validate_docx_read("filename")
    def sync_handler(filename: str) -> dict[str, Any]:
        observed["handler_thread"] = threading.get_ident()
        time.sleep(0.02)
        return {"status": "success", "filename": filename}

    assert inspect.iscoroutinefunction(sync_handler)

    result, max_lag_ms, _ = await _measure_event_loop_lag(
        sync_handler(filename=str(doc_path))
    )

    assert result["status"] == "success"
    assert observed["preflight_thread"] != loop_thread
    assert observed["handler_thread"] != loop_thread
    assert observed["preflight_thread"] == observed["handler_thread"]
    assert max_lag_ms < 50.0


async def test_tool_boundary_offloads_prepare_for_async_handler(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """True async handlers offload _prepare_call to a worker thread and await the body on the loop."""
    doc_path = tmp_path / "async_offload.docx"
    Document().save(str(doc_path))

    loop_thread = threading.get_ident()
    observed: dict[str, int] = {}

    orig_fast_check = dv._fast_check_ooxml_zip

    def _recording_fast_check(path: Path) -> None:
        observed["preflight_thread"] = threading.get_ident()
        orig_fast_check(path)

    monkeypatch.setattr(dv, "_fast_check_ooxml_zip", _recording_fast_check)

    @dv.validate_docx_read("filename")
    async def async_handler(filename: str) -> dict[str, Any]:
        observed["handler_thread"] = threading.get_ident()
        await asyncio.sleep(0)
        return {"status": "success", "filename": filename}

    result = await async_handler(filename=str(doc_path))

    assert result["status"] == "success"
    assert observed["preflight_thread"] != loop_thread
    assert observed["handler_thread"] == loop_thread


async def test_tool_boundary_preserves_tool_error_and_operation_error_in_sync_handler(
    tmp_path: Path,
) -> None:
    """Sync handlers offloaded via to_thread still propagate ToolError and map regular errors."""
    doc_path = tmp_path / "errors.docx"
    Document().save(str(doc_path))

    @dv.validate_docx_read("filename")
    def raises_tool_error(filename: str) -> dict[str, Any]:
        raise ToolError("dispatch error")

    @dv.validate_docx_read("filename")
    def raises_value_error(filename: str) -> dict[str, Any]:
        raise ValueError("bad argument")

    with pytest.raises(ToolError, match="dispatch error"):
        await raises_tool_error(filename=str(doc_path))

    err_result = await raises_value_error(filename=str(doc_path))
    assert err_result["status"] == "error"
    assert err_result["error_type"] == "validation"
    assert "bad argument" in err_result["message"]


def test_core_convert_to_pdf_retries_soffice_on_file_not_found(
    tmp_path: Path,
) -> None:
    """FileNotFoundError on libreoffice falls back to soffice and succeeds."""
    doc_path = tmp_path / "report.docx"
    Document().save(str(doc_path))
    out_pdf = tmp_path / "report.pdf"
    calls: list[str] = []

    def _fake_run(cmd: list[str], **_kwargs: Any) -> subprocess.CompletedProcess[str]:
        calls.append(cmd[0])
        if cmd[0] == "libreoffice":
            raise FileNotFoundError("libreoffice not found")
        outdir = cmd[cmd.index("--outdir") + 1]
        staged = Path(outdir) / "report.pdf"
        staged.write_bytes(b"%PDF-1.4 mock")
        return subprocess.CompletedProcess(cmd, 0, "", "")

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=_fake_run),
    ):
        result_path = core_convert_to_pdf(str(doc_path), str(out_pdf))

    assert calls == ["libreoffice", "soffice"]
    assert result_path == os.path.abspath(str(out_pdf))
    assert out_pdf.read_bytes() == b"%PDF-1.4 mock"


def test_core_convert_to_pdf_stops_immediately_on_timeout_expired(
    tmp_path: Path,
) -> None:
    """TimeoutExpired on libreoffice raises DocumentProcessingError without retrying soffice."""
    doc_path = tmp_path / "slow.docx"
    Document().save(str(doc_path))
    out_pdf = tmp_path / "slow.pdf"
    calls: list[str] = []

    def _fake_run(cmd: list[str], **_kwargs: Any) -> subprocess.CompletedProcess[str]:
        calls.append(cmd[0])
        raise subprocess.TimeoutExpired(cmd=cmd, timeout=60)

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=_fake_run),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_convert_to_pdf(str(doc_path), str(out_pdf))

    assert calls == ["libreoffice"]
    assert "timed out" in str(exc_info.value).lower()
    assert exc_info.value.suggestion


def test_core_convert_to_pdf_stops_immediately_on_called_process_error(
    tmp_path: Path,
) -> None:
    """CalledProcessError on libreoffice raises DocumentProcessingError without retrying soffice."""
    doc_path = tmp_path / "broken.docx"
    Document().save(str(doc_path))
    out_pdf = tmp_path / "broken.pdf"
    calls: list[str] = []

    def _fake_run(cmd: list[str], **_kwargs: Any) -> subprocess.CompletedProcess[str]:
        calls.append(cmd[0])
        raise subprocess.CalledProcessError(
            returncode=1, cmd=cmd, stderr="Error: source file could not be loaded"
        )

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=_fake_run),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_convert_to_pdf(str(doc_path), str(out_pdf))

    assert calls == ["libreoffice"]
    assert "source file could not be loaded" in str(exc_info.value)
    assert exc_info.value.suggestion


def test_core_convert_to_pdf_stops_immediately_when_no_pdf_produced(
    tmp_path: Path,
) -> None:
    """Clean exit without producing a PDF raises DocumentProcessingError without retrying."""
    doc_path = tmp_path / "empty_out.docx"
    Document().save(str(doc_path))
    out_pdf = tmp_path / "empty_out.pdf"
    calls: list[str] = []

    def _fake_run(cmd: list[str], **_kwargs: Any) -> subprocess.CompletedProcess[str]:
        calls.append(cmd[0])
        return subprocess.CompletedProcess(cmd, 0, "", "")

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=_fake_run),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_convert_to_pdf(str(doc_path), str(out_pdf))

    assert calls == ["libreoffice"]
    assert "without producing a pdf" in str(exc_info.value).lower()
    assert exc_info.value.suggestion


def test_core_convert_to_pdf_windows_initializes_and_uninitializes_com(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Windows docx2pdf conversion wraps convert() with pythoncom.CoInitialize/CoUninitialize."""
    doc_path = tmp_path / "win.docx"
    Document().save(str(doc_path))
    out_pdf = tmp_path / "win.pdf"

    events: list[str] = []
    fake_pythoncom = SimpleNamespace(
        CoInitialize=lambda: events.append("init"),
        CoUninitialize=lambda: events.append("uninit"),
    )
    monkeypatch.setitem(sys.modules, "pythoncom", fake_pythoncom)

    mock_convert = Mock(side_effect=lambda *_args: events.append("convert"))
    with (
        patch("platform.system", return_value="Windows"),
        patch("docx2pdf.convert", mock_convert),
    ):
        core_convert_to_pdf(str(doc_path), str(out_pdf))

    assert events == ["init", "convert", "uninit"]

    events.clear()
    failing_convert = Mock(side_effect=RuntimeError("Word COM failure"))
    with (
        patch("platform.system", return_value="Windows"),
        patch("docx2pdf.convert", failing_convert),
    ):
        with pytest.raises(DocumentProcessingError, match="Word COM failure"):
            core_convert_to_pdf(str(doc_path), str(out_pdf))

    assert events == ["init", "uninit"]
