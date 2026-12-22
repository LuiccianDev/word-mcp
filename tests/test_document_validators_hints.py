"""Tests for actionable OperationError guidance in document validators."""

import os
from pathlib import Path

import pytest

from word_mcp.validation.document_validators import (
    _check_file_writeable,
    _validate_docx_path,
    validate_docx_read,
    validate_file_write,
)


def _assert_operation_error(
    result: dict[str, object], *, expected_type: str, recoverable: bool
) -> None:
    assert result["status"] == "error"
    assert result["error_type"] == expected_type
    assert result["recoverable"] is recoverable
    assert isinstance(result["message"], str) and result["message"]
    assert isinstance(result["suggestion"], str) and result["suggestion"]


def _assert_no_host_path_leak(
    result: dict[str, object], *forbidden: Path | str
) -> None:
    serialized = f"{result.get('message', '')} {result.get('suggestion', '')} {result.get('details', '')}"
    for item in forbidden:
        assert str(item) not in serialized


def test_validate_docx_path_missing_file_includes_hint(
    tmp_path: Path, monkeypatch
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    missing = tmp_path / "missing.docx"
    result = _validate_docx_path(str(missing))
    assert result is not None
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)
    assert "does not exist" in str(result["message"])
    assert "missing.docx" in str(result["message"])
    suggestion = str(result["suggestion"])
    assert "word_document" in suggestion
    assert "list" in suggestion
    assert "create" in suggestion
    assert "build_document" in suggestion
    assert "create_document" not in suggestion
    _assert_no_host_path_leak(result, tmp_path)


def test_validate_docx_path_missing_file_full_mode_hint(
    tmp_path: Path, monkeypatch
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    missing = tmp_path / "missing.docx"
    result = _validate_docx_path(str(missing))
    assert result is not None
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)
    suggestion = str(result["suggestion"])
    assert "list_available_documents" in suggestion
    assert "create_document" in suggestion
    assert "build_document" in suggestion
    _assert_no_host_path_leak(result, tmp_path)


def test_validate_docx_path_missing_file_invalid_mode_falls_back_to_compound(
    tmp_path: Path, monkeypatch
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "invalid_mode_value")
    missing = tmp_path / "missing.docx"
    result = _validate_docx_path(str(missing))
    assert result is not None
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)
    suggestion = str(result["suggestion"])
    assert "word_document" in suggestion
    assert "create_document" not in suggestion
    _assert_no_host_path_leak(result, tmp_path)


def test_validate_docx_path_wrong_extension_includes_hint(tmp_path: Path) -> None:
    txt = tmp_path / "notes.txt"
    txt.write_text("hello", encoding="utf-8")
    result = _validate_docx_path(str(txt))
    assert result is not None
    _assert_operation_error(result, expected_type="validation", recoverable=False)
    assert "not a .docx" in str(result["message"])
    assert "notes.txt" in str(result["message"])
    assert ".docx" in str(result["suggestion"])
    _assert_no_host_path_leak(result, tmp_path)


def test_validate_docx_path_corrupt_file_includes_hint(tmp_path: Path) -> None:
    bad = tmp_path / "corrupt.docx"
    bad.write_bytes(b"not a zip")
    result = _validate_docx_path(str(bad))
    assert result is not None
    _assert_operation_error(
        result, expected_type="document_processing", recoverable=True
    )
    assert "not a valid Word document" in str(result["message"])
    assert "corrupt.docx" in str(result["message"])
    _assert_no_host_path_leak(result, tmp_path)


async def test_validate_docx_read_returns_hint_for_missing_file(
    tmp_path: Path,
) -> None:
    @validate_docx_read("filename")
    async def dummy(filename: str) -> dict[str, str]:
        return {"status": "ok"}

    result = await dummy(filename=str(tmp_path / "nope.docx"))
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)
    assert "nope.docx" in str(result["message"])
    _assert_no_host_path_leak(result, tmp_path)


async def test_validate_file_write_returns_hint_on_unwriteable_target(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from docx import Document

    doc_path = tmp_path / "locked.docx"
    Document().save(str(doc_path))
    resolved_doc = doc_path.resolve()
    real_access = os.access

    def _deny_target_write(path: os.PathLike[str] | str, mode: int) -> bool:
        if Path(path) == resolved_doc and mode == os.W_OK:
            return False
        return real_access(path, mode)

    monkeypatch.setattr(os, "access", _deny_target_write)

    @validate_file_write("filename")
    async def dummy(filename: str) -> dict[str, str]:
        return {"status": "ok"}

    result = await dummy(filename=str(doc_path))

    _assert_operation_error(result, expected_type="file_operation", recoverable=True)
    assert "is not writeable" in str(result["message"])
    assert "locked.docx" in str(result["message"])
    _assert_no_host_path_leak(result, tmp_path)


async def test_validator_preflight_redacts_oserror_and_parent_paths(
    tmp_path: Path,
) -> None:
    from unittest.mock import patch

    import word_mcp.validation.document_validators as dv

    sub = tmp_path / "sub"
    sub.mkdir()
    doc_path = sub / "locked_zip.docx"
    doc_path.write_bytes(b"placeholder")

    with patch(
        "zipfile.ZipFile",
        side_effect=PermissionError(f"[Errno 13] Permission denied: '{doc_path}'"),
    ):
        zip_err = _validate_docx_path(str(doc_path))
    assert zip_err is not None
    _assert_operation_error(zip_err, expected_type="file_operation", recoverable=True)
    assert "sub/locked_zip.docx" in str(zip_err["message"])
    _assert_no_host_path_leak(zip_err, tmp_path)

    blocker_file = tmp_path / "no_such_dir"
    blocker_file.write_text("not a dir", encoding="utf-8")
    missing_parent_target = blocker_file / "draft.docx"
    ok, err_msg = dv._check_file_writeable(missing_parent_target)
    assert ok is False
    assert str(tmp_path) not in err_msg
    assert "no_such_dir" in err_msg

    with patch("os.access", return_value=False):
        ok_unwriteable, err_unwriteable = dv._check_file_writeable(doc_path)
    assert ok_unwriteable is False
    assert "not writeable" in err_unwriteable
    assert str(tmp_path) not in err_unwriteable


def test_check_file_writeable_missing_parent_directory(tmp_path: Path) -> None:
    target = tmp_path / "missing_parent" / "doc.docx"
    ok, err = _check_file_writeable(target)
    assert ok is True
    assert err == ""


def test_check_file_writeable_unwriteable_parent_directory(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    parent = tmp_path / "ro_dir"
    parent.mkdir()
    target = parent / "doc.docx"
    resolved_parent = parent.resolve()
    real_access = os.access

    def _deny_parent_write(path: os.PathLike[str] | str, mode: int) -> bool:
        if Path(path) == resolved_parent and mode == os.W_OK:
            return False
        return real_access(path, mode)

    monkeypatch.setattr(os, "access", _deny_parent_write)

    ok, err = _check_file_writeable(target)
    assert ok is False
    assert "Parent directory" in err
    assert "is not writeable" in err


def test_check_file_writeable_readonly_existing_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = tmp_path / "readonly.docx"
    target.write_bytes(b"data")
    resolved_target = target.resolve()
    real_access = os.access

    def _deny_file_write(path: os.PathLike[str] | str, mode: int) -> bool:
        if Path(path) == resolved_target and mode == os.W_OK:
            return False
        return real_access(path, mode)

    monkeypatch.setattr(os, "access", _deny_file_write)

    ok, err = _check_file_writeable(target)
    assert ok is False
    assert "File" in err
    assert "is not writeable" in err


def test_check_file_writeable_captures_unexpected_exception(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = tmp_path / "boom.docx"
    real_resolve = Path.resolve

    def _explode(self: Path, strict: bool = False) -> Path:
        if self == target:
            raise OSError("resolve failed")
        return real_resolve(self, strict=strict)

    monkeypatch.setattr(Path, "resolve", _explode)

    ok, err = _check_file_writeable(target)
    assert ok is False
    assert "resolve failed" in err


def test_check_file_writeable_succeeds_for_writeable_target(tmp_path: Path) -> None:
    new_target = tmp_path / "new.docx"
    assert _check_file_writeable(new_target) == (True, "")

    existing_target = tmp_path / "existing.docx"
    existing_target.write_bytes(b"ok")
    assert _check_file_writeable(existing_target) == (True, "")
