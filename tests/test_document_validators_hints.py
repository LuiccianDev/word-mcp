"""Tests for actionable OperationError guidance in document validators."""

from pathlib import Path

from word_mcp.validation.document_validators import (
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


def test_validate_docx_path_missing_file_includes_hint(
    tmp_path: Path, monkeypatch
) -> None:
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    missing = tmp_path / "missing.docx"
    result = _validate_docx_path(str(missing))
    assert result is not None
    _assert_operation_error(result, expected_type="file_not_found", recoverable=False)
    assert "does not exist" in result["message"]
    suggestion = str(result["suggestion"])
    assert "word_document" in suggestion
    assert "list" in suggestion
    assert "create" in suggestion
    assert "build_document" in suggestion
    assert "create_document" not in suggestion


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


def test_validate_docx_path_wrong_extension_includes_hint(tmp_path: Path) -> None:
    txt = tmp_path / "notes.txt"
    txt.write_text("hello", encoding="utf-8")
    result = _validate_docx_path(str(txt))
    assert result is not None
    _assert_operation_error(result, expected_type="validation", recoverable=True)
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
    tmp_path: Path,
) -> None:
    from docx import Document

    doc_path = tmp_path / "locked.docx"
    Document().save(str(doc_path))

    @validate_file_write("filename")
    async def dummy(filename: str) -> dict[str, str]:
        return {"status": "ok"}

    import word_mcp.validation.document_validators as dv

    orig = dv._check_file_writeable
    dv._check_file_writeable = lambda _p: (False, "Permission denied")
    try:
        result = await dummy(filename=str(doc_path))
    finally:
        dv._check_file_writeable = orig

    _assert_operation_error(result, expected_type="file_operation", recoverable=True)
    assert "Permission denied" in result["message"]
