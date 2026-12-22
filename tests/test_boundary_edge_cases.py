"""Boundary edge-case tests for document_validators, security, and document_context."""

from __future__ import annotations

import errno
import os
import zipfile
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from fastmcp.exceptions import ToolError

import word_mcp.core.document_context as dc
import word_mcp.utils.security as sec
import word_mcp.validation.document_validators as dv
from word_mcp.core.document_context import atomic_write_target, document_context
from word_mcp.exception.exception_core import (
    DocumentProcessingError,
    FileOperationError,
    SecurityError,
    ValidationError,
)
from word_mcp.exception.exception_tools import ExceptionTool
from word_mcp.utils.security import (
    _reject_unsafe_raw_path,
    _unc_share_root,
    is_path_in_allowed_directories,
    resolve_sandboxed_path,
)
from word_mcp.validation.document_validators import (
    PathAccess,
    PathRule,
    _validate_docx_path,
    tool_boundary,
    validate_path,
)


def _assert_operation_error(
    payload: dict[str, Any],
    *,
    error_type: str,
    recoverable: bool,
    message_contains: str | None = None,
    suggestion_contains: str | None = None,
) -> None:
    assert payload["status"] == "error"
    assert payload["error_type"] == error_type
    assert payload["recoverable"] is recoverable
    assert isinstance(payload["message"], str) and payload["message"]
    assert isinstance(payload["suggestion"], str) and payload["suggestion"]
    if message_contains is not None:
        assert message_contains in payload["message"]
    if suggestion_contains is not None:
        assert suggestion_contains in payload["suggestion"]


def _write_zip(
    path: Path, entries: dict[str, bytes | str], *, compress: int = zipfile.ZIP_DEFLATED
) -> None:
    with zipfile.ZipFile(path, "w", compression=compress) as zf:
        for name, data in entries.items():
            zf.writestr(name, data)


# ---------------------------------------------------------------------------
# Requirement 1: _fast_check_ooxml_zip limits, OSError, and missing OOXML parts
# ---------------------------------------------------------------------------


def test_ooxml_zip_exceeds_max_entries(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(dv, "MAX_ZIP_ENTRIES", 2)
    archive = tmp_path / "many_entries.docx"
    _write_zip(
        archive,
        {
            "[Content_Types].xml": "<Types/>",
            "word/document.xml": "<w:document/>",
            "extra.txt": "overflow",
        },
    )

    result = _validate_docx_path(str(archive))
    assert result is not None
    _assert_operation_error(
        result,
        error_type="document_processing",
        recoverable=True,
        message_contains="maximum entry count",
        suggestion_contains="embedded objects",
    )


def test_ooxml_zip_exceeds_max_single_entry_bytes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(dv, "MAX_SINGLE_ENTRY_BYTES", 64)
    archive = tmp_path / "oversized_entry.docx"
    _write_zip(
        archive,
        {
            "[Content_Types].xml": "<Types/>",
            "word/document.xml": "X" * 128,
        },
    )

    result = _validate_docx_path(str(archive))
    assert result is not None
    _assert_operation_error(
        result,
        error_type="document_processing",
        recoverable=True,
        message_contains="maximum uncompressed size",
        suggestion_contains="ZIP bomb",
    )


def test_ooxml_zip_exceeds_max_total_uncompressed_bytes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(dv, "MAX_SINGLE_ENTRY_BYTES", 100)
    monkeypatch.setattr(dv, "MAX_UNCOMPRESSED_BYTES", 120)
    archive = tmp_path / "oversized_total.docx"
    _write_zip(
        archive,
        {
            "[Content_Types].xml": "A" * 80,
            "word/document.xml": "B" * 80,
        },
    )

    result = _validate_docx_path(str(archive))
    assert result is not None
    _assert_operation_error(
        result,
        error_type="document_processing",
        recoverable=True,
        message_contains="maximum total uncompressed size",
        suggestion_contains="ZIP bomb",
    )


def test_ooxml_zip_allows_entry_above_ratio_threshold_with_safe_ratio(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(dv, "RATIO_CHECK_THRESHOLD_BYTES", 16)
    archive = tmp_path / "safe_ratio.docx"
    _write_zip(
        archive,
        {
            "[Content_Types].xml": "<Types/>",
            "word/document.xml": "<w:document>normal content</w:document>",
        },
        compress=zipfile.ZIP_STORED,
    )

    assert _validate_docx_path(str(archive)) is None


def test_ooxml_zip_maps_oserror_to_file_operation_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    archive = tmp_path / "locked.docx"
    Document().save(archive)

    def _raise_locked(*_args: Any, **_kwargs: Any) -> Any:
        raise PermissionError("file locked by Microsoft Word")

    monkeypatch.setattr(dv.zipfile, "ZipFile", _raise_locked)

    result = _validate_docx_path(str(archive))
    assert result is not None
    _assert_operation_error(
        result,
        error_type="file_operation",
        recoverable=True,
        message_contains="Could not open document",
        suggestion_contains="Microsoft Word",
    )


@pytest.mark.parametrize(
    "entries",
    [
        {"[Content_Types].xml": "<Types/>"},
        {"word/document.xml": "<w:document/>"},
    ],
    ids=["missing_document_xml", "missing_content_types"],
)
def test_ooxml_zip_rejects_missing_required_parts(
    tmp_path: Path, entries: dict[str, str]
) -> None:
    archive = tmp_path / "incomplete.docx"
    _write_zip(archive, entries)

    result = _validate_docx_path(str(archive))
    assert result is not None
    _assert_operation_error(
        result,
        error_type="document_processing",
        recoverable=True,
        message_contains="not a valid Word document",
        suggestion_contains="Missing required OOXML parts",
    )


# ---------------------------------------------------------------------------
# Requirement 3: validate_path and tool_boundary edge cases
# ---------------------------------------------------------------------------


def test_validate_path_rejects_non_string_path(tmp_path: Path) -> None:
    with pytest.raises(ValidationError) as exc_info:
        validate_path(12345, PathAccess.DOCX_READ, param_name="filename")

    payload = ExceptionTool.handle_error(exc_info.value, operation="validate")
    _assert_operation_error(
        payload,
        error_type="validation",
        recoverable=False,
        message_contains="must be a string path",
        suggestion_contains="filename",
    )


def test_validate_path_create_file_rejects_directory_target(tmp_path: Path) -> None:
    target_dir = tmp_path / "existing.docx"
    target_dir.mkdir()

    with pytest.raises(ValidationError) as exc_info:
        validate_path(str(target_dir), PathAccess.DOCX_CREATE, param_name="filename")

    payload = ExceptionTool.handle_error(exc_info.value, operation="create")
    _assert_operation_error(
        payload,
        error_type="validation",
        recoverable=False,
        message_contains="is a directory",
        suggestion_contains="file path rather than a directory",
    )


def test_validate_path_read_dir_errors(tmp_path: Path) -> None:
    missing_dir = tmp_path / "no_such_dir"
    with pytest.raises(FileNotFoundError) as missing_exc:
        validate_path(
            str(missing_dir), PathAccess.SANDBOX_DIR_READ, param_name="directory"
        )
    missing_payload = ExceptionTool.handle_error(missing_exc.value, operation="list")
    _assert_operation_error(
        missing_payload,
        error_type="file_not_found",
        recoverable=False,
        message_contains="does not exist",
        suggestion_contains="WORD_MCP_DIRS",
    )

    regular_file = tmp_path / "not_a_dir.txt"
    regular_file.write_text("content", encoding="utf-8")
    with pytest.raises(ValidationError) as file_exc:
        validate_path(
            str(regular_file), PathAccess.SANDBOX_DIR_READ, param_name="directory"
        )
    file_payload = ExceptionTool.handle_error(file_exc.value, operation="list")
    _assert_operation_error(
        file_payload,
        error_type="validation",
        recoverable=False,
        message_contains="is not a directory",
        suggestion_contains="existing directory path",
    )


@pytest.mark.asyncio
async def test_tool_boundary_fallback_from_derivation_and_blank_fallback(
    tmp_path: Path,
) -> None:
    src_doc = tmp_path / "report.docx"
    Document().save(src_doc)

    @tool_boundary(
        {
            "filename": PathRule(PathAccess.DOCX_READ),
            "output_filename": PathRule(
                PathAccess.SANDBOX_FILE_WRITE,
                required=False,
                fallback_from="filename",
                fallback_suffix=".pdf",
            ),
        },
        operation="convert to pdf",
    )
    async def convert(
        filename: str, output_filename: str | None = None
    ) -> dict[str, Any]:
        return {"status": "success", "filename": filename, "output": output_filename}

    derived = await convert(filename=str(src_doc))
    assert derived["status"] == "success"
    assert derived["output"] == str(src_doc.with_suffix(".pdf"))

    @tool_boundary(
        {
            "output_filename": PathRule(
                PathAccess.SANDBOX_FILE_WRITE,
                required=False,
                fallback_from="source",
                fallback_suffix=".pdf",
            ),
        },
        operation="convert optional",
    )
    async def convert_optional(
        source: str = "   ", output_filename: str | None = None
    ) -> dict[str, Any]:
        return {"status": "success", "output": output_filename}

    blank = await convert_optional()
    assert blank == {"status": "success", "output": None}


@pytest.mark.asyncio
async def test_tool_boundary_missing_required_and_empty_many(tmp_path: Path) -> None:
    @tool_boundary(
        {"filename": PathRule(PathAccess.DOCX_READ, required=True)},
        operation="read doc",
    )
    async def read_doc(filename: str | None = None) -> dict[str, Any]:
        return {"status": "success", "filename": filename}

    missing_res = await read_doc()
    _assert_operation_error(
        missing_res,
        error_type="validation",
        recoverable=False,
        message_contains="Missing required parameter 'filename'",
        suggestion_contains="filename",
    )

    @tool_boundary(
        {"source_filenames": PathRule(PathAccess.DOCX_READ, many=True)},
        operation="merge docs",
        primary_path_param="source_filenames",
    )
    async def merge_docs(source_filenames: list[str] | str) -> dict[str, Any]:
        return {"status": "success", "sources": source_filenames}

    for bad_sources in ([], "not-a-list"):
        res = await merge_docs(bad_sources)
        _assert_operation_error(
            res,
            error_type="validation",
            recoverable=False,
            message_contains="non-empty list",
            suggestion_contains="source_filenames",
        )


@pytest.mark.asyncio
async def test_tool_boundary_extra_alias_matching_alias_and_async_tool_error(
    tmp_path: Path,
) -> None:
    doc_path = tmp_path / "alias_test.docx"
    Document().save(doc_path)

    @tool_boundary(
        {"filename": PathRule(PathAccess.DOCX_READ, aliases=("file_path",))},
        operation="read with extra alias",
    )
    async def read_extra_alias(filename: str | None = None) -> dict[str, Any]:
        return {"status": "success", "filename": filename}

    # Alias not in function signature routes through extra_kwargs.
    extra_res = await read_extra_alias(file_path=str(doc_path))
    assert extra_res["status"] == "success"
    assert extra_res["filename"] == str(doc_path)

    # Matching primary and alias values are accepted without conflict.
    same_res = await read_extra_alias(filename=str(doc_path), file_path=str(doc_path))
    assert same_res["status"] == "success"

    # Empty alias with non-empty primary is accepted.
    empty_alias_res = await read_extra_alias(filename=str(doc_path), file_path="")
    assert empty_alias_res["status"] == "success"

    @tool_boundary(
        {"filename": PathRule(PathAccess.DOCX_READ)},
        operation="raise tool error",
    )
    async def raise_tool_error(filename: str) -> dict[str, Any]:
        raise ToolError("dispatch failure")

    with pytest.raises(ToolError, match="dispatch failure"):
        await raise_tool_error(filename=str(doc_path))


@pytest.mark.asyncio
async def test_tool_boundary_sync_wrapper_success_error_and_tool_error(
    tmp_path: Path,
) -> None:
    doc_path = tmp_path / "sync_doc.docx"
    Document().save(doc_path)

    @tool_boundary(
        {"filename": PathRule(PathAccess.DOCX_READ)},
        operation="sync inspect",
    )
    def sync_inspect(filename: str, *, mode: str = "ok") -> dict[str, Any]:
        if mode == "tool_error":
            raise ToolError("sync tool error")
        if mode == "runtime_error":
            raise RuntimeError("unexpected sync boom")
        return {"status": "success", "filename": filename}

    ok = await sync_inspect(str(doc_path))
    assert ok == {"status": "success", "filename": str(doc_path)}

    with pytest.raises(ToolError, match="sync tool error"):
        await sync_inspect(str(doc_path), mode="tool_error")

    err = await sync_inspect(str(doc_path), mode="runtime_error")
    assert err["status"] == "error"
    assert err["error_type"] == "unknown"
    assert err["recoverable"] is False
    assert "unexpected sync boom" in err["message"]
    assert "suggestion" in err

    missing = await sync_inspect(str(tmp_path / "absent.docx"))
    _assert_operation_error(
        missing,
        error_type="file_not_found",
        recoverable=False,
        message_contains="does not exist",
    )

    @tool_boundary(
        {"other": PathRule(PathAccess.DOCX_READ)},
        operation="sync no primary",
        primary_path_param="filename",
    )
    def sync_no_primary(other: str) -> dict[str, Any]:
        return {"status": "success", "other": other}

    bad_other = await sync_no_primary(123)  # type: ignore[arg-type]
    _assert_operation_error(
        bad_other,
        error_type="validation",
        recoverable=False,
        message_contains="must be a string path",
    )


# ---------------------------------------------------------------------------
# Requirement 4: security.py edge cases
# ---------------------------------------------------------------------------


def test_security_unc_share_root_and_incomplete_unc(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert _unc_share_root("//Server/Share/sub/doc.docx") == ("server", "share")
    assert _unc_share_root("//onlyserver") is None
    assert _unc_share_root("//") is None

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    with pytest.raises(SecurityError) as exc_info:
        resolve_sandboxed_path(r"\\onlyserver")
    payload = ExceptionTool.handle_error(exc_info.value, operation="resolve")
    _assert_operation_error(
        payload,
        error_type="security_violation",
        recoverable=False,
        message_contains="UNC network path",
        suggestion_contains="WORD_MCP_DIRS",
    )


def test_security_allows_whitelisted_unc_share(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed_unc = "//fileserver/docs"
    target_unc = "//fileserver/docs/report.docx"

    # Directly confirm _reject_unsafe_raw_path permits a matching UNC share.
    _reject_unsafe_raw_path(target_unc, [allowed_unc], "filename")

    # Also verify full resolve_sandboxed_path when WORD_MCP_DIRS lists that UNC share.
    monkeypatch.setattr(sec, "get_allowed_directories", lambda: [allowed_unc])
    resolved = resolve_sandboxed_path(target_unc)
    assert resolved == Path(target_unc).resolve()


def test_security_empty_or_commas_only_allowed_dirs(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from word_mcp.exception import ConfigurationError

    monkeypatch.setenv("WORD_MCP_DIRS", " , , ")
    monkeypatch.delenv("MCP_ALLOWED_DIRECTORIES", raising=False)

    with pytest.raises(ConfigurationError) as exc_info:
        resolve_sandboxed_path("doc.docx")
    payload = ExceptionTool.handle_error(exc_info.value, operation="resolve")
    _assert_operation_error(
        payload,
        error_type="configuration",
        recoverable=False,
        message_contains="WORD_MCP_DIRS resolved to zero valid directories",
        suggestion_contains="WORD_MCP_DIRS",
    )


@pytest.mark.parametrize(
    "exc_factory",
    [
        lambda: OSError(errno.ELOOP, "symlink loop"),
        lambda: ValueError("invalid path value"),
    ],
    ids=["oserror", "valueerror"],
)
def test_security_path_resolve_oserror_and_valueerror(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    exc_factory: Any,
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    target = str(tmp_path / "broken.docx")
    real_resolve = Path.resolve

    def _failing_resolve(self: Path, strict: bool = False) -> Path:
        if str(self) == target:
            raise exc_factory()
        return real_resolve(self, strict=strict)

    monkeypatch.setattr(Path, "resolve", _failing_resolve)

    with pytest.raises(ValidationError) as exc_info:
        resolve_sandboxed_path(target)
    payload = ExceptionTool.handle_error(exc_info.value, operation="resolve")
    _assert_operation_error(
        payload,
        error_type="validation",
        recoverable=False,
        message_contains="Invalid path for 'filename'",
        suggestion_contains="valid path",
    )


def test_security_is_path_in_allowed_directories_direct(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed = tmp_path / "allowed"
    outside = tmp_path / "outside"
    allowed.mkdir()
    outside.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))

    ok, err = is_path_in_allowed_directories(allowed / "inside.docx")
    assert ok is True
    assert err is None

    ok_out, err_out = is_path_in_allowed_directories(outside / "escape.docx")
    assert ok_out is False
    assert err_out is not None and "outside configured WORD_MCP_DIRS" in err_out

    ok_bad, err_bad = is_path_in_allowed_directories("   ")
    assert ok_bad is False
    assert err_bad is not None and "non-empty" in err_bad


# ---------------------------------------------------------------------------
# Requirement 5: document_context.py error paths and temp-file cleanup
# ---------------------------------------------------------------------------


def test_atomic_write_target_missing_parent_directory(tmp_path: Path) -> None:
    missing_parent_target = tmp_path / "nonexistent_dir" / "out.docx"
    with atomic_write_target(missing_parent_target) as tmp_target:
        Document().save(tmp_target)
    assert missing_parent_target.is_file()

    blocker_file = tmp_path / "file_not_dir"
    blocker_file.write_text("blocker", encoding="utf-8")
    blocked_target = blocker_file / "out.docx"
    with pytest.raises(FileOperationError):
        with atomic_write_target(blocked_target):
            pass  # pragma: no cover


def test_atomic_write_target_permission_error_on_replace_cleans_temp_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc_path = tmp_path / "locked_save.docx"
    doc = Document()
    doc.add_paragraph("Original")
    doc.save(doc_path)

    captured_tmp: list[Path] = []

    def _fail_replace(src: Any, dst: Any) -> None:
        raise PermissionError("target locked by Word")

    monkeypatch.setattr(os, "replace", _fail_replace)

    with pytest.raises(FileOperationError) as exc_info:
        with atomic_write_target(doc_path) as tmp_target:
            captured_tmp.append(tmp_target)
            tmp_target.write_bytes(b"staged-bytes")

    payload = ExceptionTool.handle_error(exc_info.value, operation="save")
    _assert_operation_error(
        payload,
        error_type="file_operation",
        recoverable=True,
        message_contains="Cannot replace target file",
        suggestion_contains="Microsoft Word",
    )

    assert len(captured_tmp) == 1
    assert not captured_tmp[0].exists()
    leftovers = [p for p in tmp_path.iterdir() if p.name != "locked_save.docx"]
    assert leftovers == []
    assert [p.text for p in Document(doc_path).paragraphs] == ["Original"]


def test_document_context_invalid_mode(tmp_path: Path) -> None:
    doc_path = tmp_path / "mode_test.docx"

    with pytest.raises(ValidationError) as exc_info:
        with document_context(doc_path, mode="append"):
            pass  # pragma: no cover

    payload = ExceptionTool.handle_error(exc_info.value, operation="open")
    _assert_operation_error(
        payload,
        error_type="validation",
        recoverable=False,
        message_contains="Unsupported document_context mode",
    )


def test_document_context_missing_file_in_read_mode(tmp_path: Path) -> None:
    missing_doc = tmp_path / "absent.docx"

    with pytest.raises(DocumentProcessingError) as exc_info:
        with document_context(missing_doc, mode="read"):
            pass  # pragma: no cover

    payload = ExceptionTool.handle_error(exc_info.value, operation="read")
    _assert_operation_error(
        payload,
        error_type="document_processing",
        recoverable=True,
        message_contains="Document not found",
    )


def test_document_context_package_not_found_error(tmp_path: Path) -> None:
    corrupt_doc = tmp_path / "corrupt.docx"
    corrupt_doc.write_bytes(b"definitely not a docx package")

    with pytest.raises(DocumentProcessingError) as exc_info:
        with document_context(corrupt_doc, mode="read"):
            pass  # pragma: no cover

    payload = ExceptionTool.handle_error(exc_info.value, operation="read")
    _assert_operation_error(
        payload,
        error_type="document_processing",
        recoverable=True,
        message_contains="not a valid Word document (.docx)",
    )


def test_document_context_generic_oserror_maps_to_file_operation_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc_path = tmp_path / "io_error.docx"
    Document().save(doc_path)

    def _raise_eio(*_args: Any, **_kwargs: Any) -> Any:
        raise OSError(errno.EIO, "input/output error")

    monkeypatch.setattr(dc, "Document", _raise_eio)

    with pytest.raises(FileOperationError) as exc_info:
        with document_context(doc_path, mode="read"):
            pass  # pragma: no cover

    payload = ExceptionTool.handle_error(exc_info.value, operation="read")
    _assert_operation_error(
        payload,
        error_type="file_operation",
        recoverable=True,
        message_contains="File system error",
    )
