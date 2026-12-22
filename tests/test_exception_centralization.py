"""Tests for exception centralization module."""

import ast
import logging
from pathlib import Path
from typing import Any

import pytest
from docx import Document

from word_mcp.exception import (
    ConfigurationError,
    DocumentProcessingError,
    ExceptionTool,
    FileOperationError,
    SecurityError,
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
        assert error_info["recoverable"] is False

    def test_to_operation_error_unknown_exception_not_recoverable_with_suggestion(self):
        """Unmapped exceptions return recoverable=False and an actionable suggestion."""
        op_error = ExceptionTool.to_operation_error(RuntimeError("internal bug"))
        assert op_error.error_type == "unknown"
        assert op_error.recoverable is False
        assert op_error.suggestion is not None
        assert "log" in op_error.suggestion.lower()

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


def test_unrecognized_image_and_input_exception_mapping():
    from docx.image.exceptions import UnrecognizedImageError

    img_err = UnrecognizedImageError()
    img_info = ExceptionTool.get_error_info(img_err)
    assert img_info["error_type"] == "validation"
    assert img_info["recoverable"] is False
    assert img_info["message"].strip() != ""

    img_op = ExceptionTool.to_operation_error(img_err)
    assert img_op.error_type == "validation"
    assert img_op.recoverable is False
    assert img_op.message.strip() != ""
    assert img_op.suggestion is not None and "PNG" in img_op.suggestion

    for exc in (
        TypeError("expected str"),
        AttributeError("'int' object has no attribute 'lower'"),
        ValueError("bad value"),
        IndexError("out of range"),
        KeyError("missing"),
    ):
        info = ExceptionTool.get_error_info(exc)
        assert info["error_type"] == "validation"
        assert info["recoverable"] is True
        op = ExceptionTool.to_operation_error(exc)
        assert op.suggestion is not None

    empty_val = ExceptionTool.get_error_info(ValueError(""))
    assert empty_val["message"] == "ValueError"
    empty_unknown = ExceptionTool.get_error_info(RuntimeError(""))
    assert empty_unknown["message"] == "RuntimeError"


def test_known_mapped_exceptions_preserve_error_type_and_recoverable():
    """Known mapped exceptions keep their existing error_type and recoverable flags."""
    expected = [
        (SecurityError("denied"), "security_violation", False),
        (DocumentProcessingError("corrupt"), "document_processing", True),
        (ValidationError("bad"), "validation", False),
        (FileOperationError("io"), "file_operation", True),
        (StyleError("style"), "style", True),
        (ConfigurationError("cfg"), "configuration", False),
        (FileNotFoundError("missing"), "file_not_found", False),
        (PermissionError("locked"), "permission_denied", False),
        (OSError("os"), "file_operation", True),
    ]
    for exc, expected_type, expected_recoverable in expected:
        info = ExceptionTool.get_error_info(exc)
        assert info["error_type"] == expected_type
        assert info["recoverable"] is expected_recoverable


class TestNarrowedHandlerWarnings:
    """Verify narrowed fallback handlers emit warnings instead of failing silently."""

    def test_get_resolved_hints_logs_warning_on_unresolved_forward_ref(
        self, caplog: pytest.LogCaptureFixture
    ):
        from word_mcp.tools.compound_tools import _get_resolved_hints

        async def _broken_handler(x: "NonExistentForwardType") -> dict[str, Any]:  # type: ignore[name-defined]  # noqa: F821
            return {"x": x}

        with caplog.at_level(logging.WARNING, logger="word_mcp.tools.compound_tools"):
            hints = _get_resolved_hints(_broken_handler)

        assert hints == {}
        assert any(
            "Failed to resolve type hints" in rec.getMessage()
            and "_broken_handler" in rec.getMessage()
            for rec in caplog.records
        )

    def test_get_type_adapter_logs_warning_on_unsupported_annotation(
        self, caplog: pytest.LogCaptureFixture
    ):
        from word_mcp.tools.compound_tools import (
            _TYPE_ADAPTER_CACHE,
            _get_type_adapter,
        )

        class _UnsupportedAnnotation:
            pass

        _TYPE_ADAPTER_CACHE.pop(_UnsupportedAnnotation, None)
        with caplog.at_level(logging.WARNING, logger="word_mcp.tools.compound_tools"):
            adapter = _get_type_adapter(_UnsupportedAnnotation)

        assert adapter is None
        assert any(
            "Failed to build TypeAdapter" in rec.getMessage()
            and "_UnsupportedAnnotation" in rec.getMessage()
            for rec in caplog.records
        )

    def test_ensure_heading_style_logs_warning_on_style_error(
        self, caplog: pytest.LogCaptureFixture
    ):
        from word_mcp.core.styles import ensure_heading_style

        class _BrokenStyles:
            def __contains__(self, _name: str) -> bool:
                return False

            def add_style(self, name: str, _style_type: Any) -> Any:
                raise ValueError(f"cannot create {name}")

        class _FakeDoc:
            styles = _BrokenStyles()

        with caplog.at_level(logging.WARNING, logger="word_mcp.core.styles"):
            ensure_heading_style(_FakeDoc())  # type: ignore[arg-type]

        assert any(
            "Failed to ensure Heading 1 style" in rec.getMessage()
            for rec in caplog.records
        )

    def test_ensure_table_style_logs_warning_on_style_error(
        self, caplog: pytest.LogCaptureFixture
    ):
        from word_mcp.core.styles import ensure_table_style

        class _BrokenStyles:
            def __contains__(self, _name: str) -> bool:
                return False

            def add_style(self, name: str, _style_type: Any) -> Any:
                raise KeyError(f"missing base for {name}")

        class _FakeDoc:
            styles = _BrokenStyles()

        with caplog.at_level(logging.WARNING, logger="word_mcp.core.styles"):
            ensure_table_style(_FakeDoc())  # type: ignore[arg-type]

        assert any(
            "Failed to create Table Grid style" in rec.getMessage()
            for rec in caplog.records
        )

    def test_core_add_table_handles_missing_table_grid_style_safely(
        self, caplog: pytest.LogCaptureFixture
    ):
        from word_mcp.core.tables import core_add_table

        doc = Document()
        real_add_table = doc.add_table

        class _TableWithMissingGridStyle:
            def __init__(self, inner: Any) -> None:
                self._inner = inner

            @property
            def style(self) -> Any:
                return self._inner.style

            @style.setter
            def style(self, value: Any) -> None:
                if value == "Table Grid":
                    raise KeyError("no style with name 'Table Grid'")
                self._inner.style = value

            @property
            def rows(self) -> Any:
                return self._inner.rows

            def cell(self, row_idx: int, col_idx: int) -> Any:
                return self._inner.cell(row_idx, col_idx)

        def _patched_add_table(rows: int, cols: int) -> Any:
            return _TableWithMissingGridStyle(real_add_table(rows=rows, cols=cols))

        doc.add_table = _patched_add_table  # type: ignore[method-assign]
        with caplog.at_level(logging.WARNING, logger="word_mcp.core.tables"):
            table = core_add_table(doc, rows=1, cols=2, data=[["A", "B"]])

        assert table.cell(0, 0).text == "A"
        assert table.cell(0, 1).text == "B"
        assert any("Table Grid" in rec.getMessage() for rec in caplog.records)

    def test_batch_table_invalid_style_logs_warning(
        self, caplog: pytest.LogCaptureFixture
    ):
        from word_mcp.core.batch import render_element

        doc = Document()
        with caplog.at_level(logging.WARNING, logger="word_mcp.core.batch"):
            rendered = render_element(
                doc,
                {
                    "type": "table",
                    "headers": ["Col"],
                    "rows": [["Val"]],
                    "style": "NonExistentTableStyleXYZ",
                },
            )

        assert rendered == "table"
        assert len(doc.tables) == 1
        assert any(
            "NonExistentTableStyleXYZ" in rec.getMessage() for rec in caplog.records
        )


# Approved non-raising broad exception handlers that explicitly convert errors
# into canonical OperationError payloads or (False, reason) status tuples.
_APPROVED_BROAD_HANDLERS: set[tuple[str, str]] = {
    ("core/protection.py", "remove_protection_info"),
    ("server.py", "on_call_tool"),
    ("utils/path_redaction.py", "filter"),
    ("validation/document_validators.py", "_check_file_writeable"),
    ("validation/document_validators.py", "_validate_docx_path"),
    ("validation/document_validators.py", "async_wrapper"),
    ("validation/document_validators.py", "sync_wrapper"),
}


def _is_broad_except(handler: ast.ExceptHandler) -> bool:
    """Return True if handler catches bare except, Exception, or BaseException."""
    if handler.type is None:
        return True
    if isinstance(handler.type, ast.Name):
        return handler.type.id in ("Exception", "BaseException")
    if isinstance(handler.type, ast.Tuple):
        return any(
            isinstance(elt, ast.Name) and elt.id in ("Exception", "BaseException")
            for elt in handler.type.elts
        )
    return False


def _is_silent_return(stmt: ast.stmt) -> bool:
    """Return True if stmt is a bare or empty-value return (None, {}, [], '', False)."""
    if not isinstance(stmt, ast.Return):
        return False
    val = stmt.value
    if val is None:
        return True
    if isinstance(val, ast.Constant) and val.value in (None, False, ""):
        return True
    if isinstance(val, (ast.Dict, ast.List, ast.Tuple, ast.Set)) and not (
        val.keys if isinstance(val, ast.Dict) else val.elts
    ):
        return True
    return False


def _is_pass_or_ellipsis(stmt: ast.stmt) -> bool:
    if isinstance(stmt, ast.Pass):
        return True
    if (
        isinstance(stmt, ast.Expr)
        and isinstance(stmt.value, ast.Constant)
        and stmt.value.value is Ellipsis
    ):
        return True
    return False


def _find_unapproved_broad_handlers(source: str, rel_path: str) -> list[str]:
    """Scan Python source for unapproved broad except handlers with pass or silent returns."""
    tree = ast.parse(source, filename=rel_path)
    violations: list[str] = []

    def _visit(node: ast.AST, func_name: str) -> None:
        current_func = func_name
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            current_func = node.name

        if isinstance(node, ast.ExceptHandler) and _is_broad_except(node):
            has_raise = any(isinstance(sub, ast.Raise) for sub in ast.walk(node))
            has_pass = any(_is_pass_or_ellipsis(stmt) for stmt in node.body)
            has_silent_return = any(_is_silent_return(stmt) for stmt in node.body)
            is_approved = (rel_path, current_func) in _APPROVED_BROAD_HANDLERS

            if has_pass or has_silent_return or (not has_raise and not is_approved):
                violations.append(
                    f"{rel_path}:{node.lineno} in {current_func}: "
                    "unapproved broad exception handler"
                )

        for child in ast.iter_child_nodes(node):
            _visit(child, current_func)

    _visit(tree, "<module>")
    return violations


def test_no_unapproved_silent_broad_exception_handlers_in_src():
    """AST regression test: reject any unapproved broad except handler in src/word_mcp/."""
    src_root = Path(__file__).resolve().parent.parent / "src" / "word_mcp"
    all_violations: list[str] = []
    for py_file in sorted(src_root.rglob("*.py")):
        rel_path = py_file.relative_to(src_root).as_posix()
        all_violations.extend(
            _find_unapproved_broad_handlers(
                py_file.read_text(encoding="utf-8"), rel_path
            )
        )
    assert all_violations == [], (
        "Found unapproved broad exception handlers:\n" + "\n".join(all_violations)
    )


def test_ast_regression_audit_rejects_silent_broad_handlers():
    """Verify the AST audit flags synthetic except Exception: pass and silent returns."""
    bad_snippets = [
        "def f():\n    try:\n        x()\n    except Exception:\n        pass\n",
        "def f():\n    try:\n        x()\n    except Exception:\n        return {}\n",
        "def f():\n    try:\n        x()\n    except Exception:\n        return None\n",
        "def f():\n    try:\n        x()\n    except:\n        pass\n",
    ]
    for snippet in bad_snippets:
        violations = _find_unapproved_broad_handlers(snippet, "synthetic.py")
        assert len(violations) == 1, f"Expected violation for:\n{snippet}"
