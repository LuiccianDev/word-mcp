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


def test_validate_docx_path_missing_file_includes_hint(tmp_path: Path) -> None:
    missing = tmp_path / "missing.docx"
    result = _validate_docx_path(str(missing))
    assert result is not None
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)
    assert "does not exist" in result["message"]
    assert "create_document" in str(result["suggestion"])


def test_validate_docx_path_wrong_extension_includes_hint(tmp_path: Path) -> None:
    txt = tmp_path / "notes.txt"
    txt.write_text("hello", encoding="utf-8")
    result = _validate_docx_path(str(txt))
    assert result is not None
    _assert_operation_error(result, expected_type="validation", recoverable=False)
    assert "not a .docx" in result["message"]
    assert ".docx" in str(result["suggestion"])


def test_validate_docx_path_corrupt_file_includes_hint(tmp_path: Path) -> None:
    bad = tmp_path / "corrupt.docx"
    bad.write_bytes(b"not a zip")
    result = _validate_docx_path(str(bad))
    assert result is not None
    _assert_operation_error(
        result, expected_type="document_processing", recoverable=True
    )
    assert "not a valid Word document" in result["message"]


async def test_validate_docx_read_returns_hint_for_missing_file(
    tmp_path: Path,
) -> None:
    @validate_docx_read("filename")
    async def dummy(filename: str) -> dict[str, str]:
        return {"status": "ok"}

    result = await dummy(filename=str(tmp_path / "nope.docx"))
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)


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
    assert "is not writeable" in result["message"]


def test_check_file_writeable_missing_parent_directory(tmp_path: Path) -> None:
    target = tmp_path / "missing_parent" / "doc.docx"
    ok, err = _check_file_writeable(target)
    assert ok is False
    assert "Parent directory" in err
    assert "does not exist" in err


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

    def _explode(self: Path, strict: bool = False) -> Path:
        raise OSError("resolve failed")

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
