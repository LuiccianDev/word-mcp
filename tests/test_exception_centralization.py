"""Tests for exception centralization module."""

import pytest

from word_mcp.exception import (
    ConfigurationError,
    DocumentProcessingError,
    ExceptionTool,
    FileOperationError,
    StyleError,
    ValidationError,
)


class TestExceptionCore:
    """Tests for ExceptionCore exceptions."""

    def test_document_processing_error(self):
        """Test DocumentProcessingError creation and inheritance."""
        error = DocumentProcessingError("Test error message")
        assert isinstance(error, Exception)
        assert str(error) == "Test error message"

    def test_validation_error(self):
        """Test ValidationError inherits from ValueError."""
        error = ValidationError("Invalid input")
        assert isinstance(error, ValueError)
        assert isinstance(error, Exception)
        assert str(error) == "Invalid input"

    def test_file_operation_error(self):
        """Test FileOperationError inherits from IOError."""
        error = FileOperationError("File not found")
        assert isinstance(error, IOError)
        assert isinstance(error, Exception)
        assert str(error) == "File not found"

    def test_style_error(self):
        """Test StyleError creation."""
        error = StyleError("Style not found")
        assert isinstance(error, Exception)
        assert str(error) == "Style not found"

    def test_configuration_error(self):
        """Test ConfigurationError creation."""
        error = ConfigurationError("Invalid config")
        assert isinstance(error, Exception)
        assert str(error) == "Invalid config"


class TestExceptionTool:
    """Tests for ExceptionTool utilities."""

    def test_get_error_info_known_exception(self):
        """Test get_error_info with known exception types."""
        error_info = ExceptionTool.get_error_info(DocumentProcessingError("test"))
        assert error_info["error_type"] == "document_processing"
        assert error_info["recoverable"] is True
        assert error_info["message"] == "test"

    def test_get_error_info_validation_error(self):
        """Test get_error_info with ValidationError."""
        error_info = ExceptionTool.get_error_info(ValidationError("invalid"))
        assert error_info["error_type"] == "validation"
        assert error_info["recoverable"] is False

    def test_get_error_info_file_operation_error(self):
        """Test get_error_info with FileOperationError."""
        error_info = ExceptionTool.get_error_info(FileOperationError("file error"))
        assert error_info["error_type"] == "file_operation"
        assert error_info["recoverable"] is True

    def test_get_error_info_unknown_exception(self):
        """Test get_error_info with unknown exception."""
        error_info = ExceptionTool.get_error_info(RuntimeError("unknown"))
        assert error_info["error_type"] == "unknown"
        assert error_info["recoverable"] is True

    def test_to_operation_error(self):
        """Test conversion of exception to OperationError."""
        op_error = ExceptionTool.to_operation_error(
            DocumentProcessingError("test error"),
            suggestion="Check the document format",
        )
        assert op_error.status == "error"
        assert op_error.error_type == "document_processing"
        assert op_error.message == "test error"
        assert op_error.suggestion == "Check the document format"
        assert op_error.recoverable is True

    def test_handle_error_returns_dict(self):
        """Test handle_error returns standardized dictionary."""
        result = ExceptionTool.handle_error(
            FileOperationError("test"), filename="test.docx", operation="read"
        )
        assert isinstance(result, dict)
        assert result["status"] == "error"
        assert result["error_type"] == "file_operation"
        assert "recoverable" in result

    def test_handle_error_with_filename(self):
        """Test handle_error includes filename in message."""
        result = ExceptionTool.handle_error(
            Exception("test error"), filename="test.docx", operation="read"
        )
        assert "test.docx" in result["message"]
        assert "read" in result["message"]

    def test_handle_error_without_context(self):
        """Test handle_error without optional context."""
        result = ExceptionTool.handle_error(Exception("test error"))
        assert result["message"] == "test error"

    def test_get_suggestion(self):
        """Test _get_suggestion returns appropriate suggestions."""
        suggestion = ExceptionTool._get_suggestion("document_processing", Exception())
        assert suggestion is not None
        assert "document" in suggestion.lower() or "format" in suggestion.lower()

        suggestion = ExceptionTool._get_suggestion("validation", Exception())
        assert suggestion is not None
        assert "input" in suggestion.lower() or "parameter" in suggestion.lower()

        suggestion = ExceptionTool._get_suggestion("file_operation", Exception())
        assert suggestion is not None
        assert "permission" in suggestion.lower() or "file" in suggestion.lower()

    def test_exception_mapping_coverage(self):
        """Test that all core exceptions are mapped."""
        exceptions_to_test = [
            (DocumentProcessingError, "document_processing"),
            (ValidationError, "validation"),
            (FileOperationError, "file_operation"),
            (StyleError, "style"),
            (ConfigurationError, "configuration"),
        ]

        for exc_class, expected_type in exceptions_to_test:
            error_info = ExceptionTool.get_error_info(exc_class("test"))
            assert error_info["error_type"] == expected_type, (
                f"{exc_class.__name__} should map to {expected_type}"
            )


class TestExceptionImportFromPackage:
    """Tests for importing exceptions from package level."""

    def test_import_from_word_mcp(self):
        """Test exceptions can be imported from word_mcp package."""
        from word_mcp import (
            ConfigurationError,
            DocumentProcessingError,
            ExceptionTool,
            FileOperationError,
            StyleError,
            ValidationError,
        )

        assert DocumentProcessingError is not None
        assert ValidationError is not None
        assert FileOperationError is not None
        assert StyleError is not None
        assert ConfigurationError is not None
        assert ExceptionTool is not None


class TestExceptionCentralization:
    """Tests to verify exception centralization works correctly."""

    def test_exceptions_available_from_exception_module(self):
        """Test all exceptions are available from word_mcp.exception."""
        from word_mcp.exception import (
            ConfigurationError,
            DocumentProcessingError,
            FileOperationError,
            StyleError,
            ValidationError,
        )

        error = DocumentProcessingError("test")
        assert str(error) == "test"

        error = ValidationError("test")
        assert isinstance(error, ValueError)

        error = FileOperationError("test")
        assert isinstance(error, IOError)

        error = StyleError("test")
        assert isinstance(error, Exception)

        error = ConfigurationError("test")
        assert isinstance(error, Exception)

    def test_core_exceptions_module_removed(self):
        """Verify core/exceptions.py has been removed."""
        import importlib
        import sys

        assert "word_mcp.core.exceptions" not in sys.modules
        with pytest.raises(ModuleNotFoundError):
            importlib.import_module("word_mcp.core.exceptions")


def test_oserror_subclasses_not_shadowed_by_oserror():
    fnf_info = ExceptionTool.get_error_info(FileNotFoundError("missing.docx"))
    assert fnf_info["error_type"] == "file_not_found"
    assert fnf_info["recoverable"] is False

    perm_info = ExceptionTool.get_error_info(PermissionError("locked.docx"))
    assert perm_info["error_type"] == "permission_denied"
    assert perm_info["recoverable"] is False

    os_info = ExceptionTool.get_error_info(OSError("generic io"))
    assert os_info["error_type"] == "file_operation"
    assert os_info["recoverable"] is True


def test_bare_key_error_and_index_error_map_to_unknown():
    key_info = ExceptionTool.get_error_info(KeyError("missing_internal_key"))
    assert key_info["error_type"] == "unknown"

    index_info = ExceptionTool.get_error_info(IndexError("internal_index_bug"))
    assert index_info["error_type"] == "unknown"


def test_exception_mapping_has_no_duplicate_ioerror_or_bare_lookup_keys():
    import ast
    import inspect

    assert KeyError not in ExceptionTool.EXCEPTION_MAPPING
    assert IndexError not in ExceptionTool.EXCEPTION_MAPPING
    assert OSError in ExceptionTool.EXCEPTION_MAPPING

    source = inspect.getsource(ExceptionTool)
    tree = ast.parse(source)
    dict_keys: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            if node.target.id == "EXCEPTION_MAPPING" and isinstance(
                node.value, ast.Dict
            ):
                for key in node.value.keys:
                    if isinstance(key, ast.Name):
                        dict_keys.append(key.id)
    assert "IOError" not in dict_keys
    assert dict_keys.count("OSError") == 1


def test_out_of_range_user_indices_raise_validation_error():
    from docx import Document

    from word_mcp.core.content import core_batch_edit, core_delete_paragraph
    from word_mcp.core.document import core_get_paragraph_text
    from word_mcp.core.footnotes import core_add_endnote, core_add_footnote
    from word_mcp.core.formatting import core_format_text
    from word_mcp.core.headers_footers import (
        core_set_section_footer,
        core_set_section_header,
    )
    from word_mcp.core.links import core_add_bookmark, core_add_hyperlink
    from word_mcp.core.properties import core_set_page_layout
    from word_mcp.core.tables import core_get_tables

    doc = Document()
    doc.add_paragraph("Only paragraph")

    calls = [
        lambda: core_get_paragraph_text(doc, 5),
        lambda: core_delete_paragraph(doc, 5),
        lambda: core_batch_edit(
            doc, [{"op": "replace_paragraph", "paragraph_index": 5, "text": "x"}]
        ),
        lambda: core_batch_edit(
            doc, [{"op": "insert_after_paragraph", "paragraph_index": 5, "text": "x"}]
        ),
        lambda: core_add_footnote(doc, 5, "note"),
        lambda: core_add_endnote(doc, 5, "end"),
        lambda: core_add_bookmark(doc, 5, "bm"),
        lambda: core_add_hyperlink(doc, 5, "click", url="https://example.com"),
        lambda: core_format_text(doc, 5, 0, 2, bold=True),
        lambda: core_set_section_header(doc, "hdr", section_idx=5),
        lambda: core_set_section_footer(doc, "ftr", section_idx=5),
        lambda: core_set_page_layout(doc, section_idx=5),
        lambda: core_get_tables(doc, table_index=0),
    ]

    for call in calls:
        with pytest.raises(ValidationError) as exc_info:
            call()
        err = ExceptionTool.get_error_info(exc_info.value)
        assert err["error_type"] == "validation"
        assert err["recoverable"] is False


def test_core_add_heading_and_table_guard_missing_styles_and_empty_runs():
    from unittest.mock import patch

    from docx import Document

    from word_mcp.core.content import core_add_heading
    from word_mcp.core.tables import core_add_table

    # Fallback in core_add_heading with empty text (no runs) and missing Normal style
    doc = Document()
    with (
        patch.object(doc, "add_heading", side_effect=KeyError("Heading 1")),
        patch.object(type(doc.styles), "__getitem__", side_effect=KeyError("Normal")),
    ):
        res = core_add_heading(doc, "", level=1)
    assert res["fallback_applied"] is True
    assert res["heading_text"] == ""

    # core_add_table tolerates missing "Table Grid" style
    table_doc = Document()
    orig_add_table = table_doc.add_table

    class _TableWithoutGrid:
        def __init__(self, real_table):
            self._real = real_table

        @property
        def style(self):
            return self._real.style

        @style.setter
        def style(self, value):
            if value == "Table Grid":
                raise KeyError("no style with name 'Table Grid'")
            self._real.style = value

        def cell(self, r, c):
            return self._real.cell(r, c)

    with patch.object(
        table_doc,
        "add_table",
        side_effect=lambda rows, cols: _TableWithoutGrid(orig_add_table(rows, cols)),
    ):
        tbl = core_add_table(table_doc, 1, 1, data=[["ok"]])
    assert tbl.cell(0, 0).text == "ok"


@pytest.mark.asyncio
async def test_format_table_out_of_range_returns_validation_error(
    tmp_path, monkeypatch
):
    from docx import Document

    from word_mcp.tools.format_tools import format_table

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "no_tables.docx"
    Document().save(doc_path)

    res = await format_table(str(doc_path), table_index=0, has_header_row=True)
    assert res["status"] == "error"
    assert res["error_type"] == "validation"
    assert res["recoverable"] is False


def test_check_file_writeable_rejects_readonly_ancestor(tmp_path):
    import os

    from word_mcp.validation.document_validators import _check_file_writeable

    if os.name != "posix" or os.geteuid() == 0:
        pytest.skip("POSIX non-root permission test")

    ro_dir = tmp_path / "readonly_parent"
    ro_dir.mkdir()
    ro_dir.chmod(0o555)
    try:
        ok, err = _check_file_writeable(ro_dir / "nested" / "deep" / "out.docx")
        assert ok is False
        assert "not writeable" in err
        assert not (ro_dir / "nested").exists()
    finally:
        ro_dir.chmod(0o755)
