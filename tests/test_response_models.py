"""Tests for response models and FastMCP outputSchema contracts."""

from __future__ import annotations

import ast
import inspect
import warnings
from pathlib import Path

import pytest
from docx import Document
from pydantic import BaseModel, ValidationError

import word_mcp.models.response_models as rm
from word_mcp.models.response_models import (
    CompoundActionHelp,
    CompoundHelpResult,
    CompoundOptionalParam,
    DocumentInfo,
    DocumentInfoProperties,
    DocumentListItem,
    DocumentOutline,
    OperationError,
    OperationResult,
    OutlineParagraph,
    OutlineTable,
    PaginatedDocumentList,
    PaginationInfo,
)
from word_mcp.server import create_server


ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = ROOT / "src" / "word_mcp"


class TestDocumentInfo:
    """Tests for reconciled DocumentInfo model."""

    def test_create_document_info_with_all_fields(self) -> None:
        info = DocumentInfo(
            properties=DocumentInfoProperties(
                filename="document.docx",
                path="/path/to/document.docx",
                size_kb=12.5,
                title="Test Document",
                author="John Doe",
                subject="Test Subject",
                keywords="test, document",
                comments="Test comments",
                category="Reports",
                last_modified_by="Jane Doe",
                created="2024-01-01T00:00:00",
                modified="2024-01-02T00:00:00",
            ),
            response_format="markdown",
        )
        assert info.status == "success"
        assert info.result_type == "document_info"
        assert info.properties.filename == "document.docx"
        assert info.properties.title == "Test Document"
        assert info.properties.size_kb == 12.5

    def test_create_document_info_minimal(self) -> None:
        info = DocumentInfo(
            properties=DocumentInfoProperties(
                filename="document.docx",
                path="/path/to/document.docx",
                size_kb=0.0,
            )
        )
        assert info.properties.filename == "document.docx"
        assert info.properties.title is None
        assert info.properties.author is None

    def test_document_info_validation(self) -> None:
        with pytest.raises(ValidationError):
            DocumentInfo(
                properties=DocumentInfoProperties(
                    filename="document.docx",
                    path="/path/to/document.docx",
                    size_kb="not a number",  # type: ignore[arg-type]
                )
            )


class TestPaginatedDocumentList:
    """Tests for reconciled PaginatedDocumentList model."""

    def test_create_paginated_list(self) -> None:
        documents = [
            DocumentListItem(
                name="doc1.docx",
                path="/path/to/doc1.docx",
                size_kb=100.5,
                source_directory="/documents",
            ),
            DocumentListItem(
                name="doc2.docx",
                path="/path/to/doc2.docx",
                size_kb=200.0,
                source_directory="/documents",
            ),
        ]

        result = PaginatedDocumentList(
            status="success",
            message="Found 2 Word document(s). Showing page 1.",
            documents=documents,
            pagination=PaginationInfo(
                page=1,
                page_size=20,
                total=2,
                has_more=False,
            ),
            response_format="markdown",
        )

        assert result.status == "success"
        assert result.result_type == "document_list"
        assert result.pagination.total == 2
        assert len(result.documents) == 2
        assert result.pagination.has_more is False
        assert result.pagination.page == 1
        assert result.pagination.page_size == 20

    def test_paginated_list_with_more_results(self) -> None:
        result = PaginatedDocumentList(
            message="Found 50 Word document(s). Showing page 1.",
            documents=[],
            pagination=PaginationInfo(
                page=1,
                page_size=20,
                total=50,
                has_more=True,
            ),
        )

        assert result.pagination.has_more is True
        assert result.pagination.total == 50


class TestOperationResult:
    """Tests for OperationResult model."""

    def test_create_success_result(self) -> None:
        result = OperationResult(
            status="success",
            message="Document created successfully",
            details={"filename": "test.docx"},
        )
        assert result.status == "success"
        assert result.result_type == "operation"
        assert result.message == "Document created successfully"
        assert result.details == {"filename": "test.docx"}

    def test_create_success_result_minimal(self) -> None:
        result = OperationResult(
            message="Operation completed",
        )
        assert result.status == "success"
        assert result.details is None


class TestOperationError:
    """Tests for OperationError model."""

    def test_create_error(self) -> None:
        error = OperationError(
            status="error",
            error_type="FileNotFoundError",
            message="File not found",
            suggestion="Check the file path and try again",
            recoverable=True,
        )
        assert error.status == "error"
        assert error.result_type == "error"
        assert error.error_type == "FileNotFoundError"
        assert error.recoverable is True

    def test_create_non_recoverable_error(self) -> None:
        error = OperationError(
            status="error",
            error_type="CorruptedFileError",
            message="File is corrupted",
            recoverable=False,
        )
        assert error.recoverable is False

    def test_error_defaults(self) -> None:
        error = OperationError(
            error_type="TestError",
            message="Test error message",
        )
        assert error.recoverable is True
        assert error.suggestion is None
        assert error.details is None


class TestDocumentOutline:
    """Tests for reconciled DocumentOutline model."""

    def test_create_document_outline(self) -> None:
        outline = DocumentOutline(
            paragraphs=[
                OutlineParagraph(index=0, text="Introduction", style="Heading 1"),
                OutlineParagraph(index=1, text="Body paragraph", style="Normal"),
            ],
            tables=[
                OutlineTable(
                    index=0,
                    rows=2,
                    columns=2,
                    preview=[["Col1", "Col2"], ["A", "B"]],
                )
            ],
        )

        assert outline.result_type == "document_outline"
        assert len(outline.paragraphs) == 2
        assert len(outline.tables) == 1
        assert outline.paragraphs[0].style == "Heading 1"
        assert outline.tables[0].preview[0] == ["Col1", "Col2"]

    def test_empty_outline(self) -> None:
        outline = DocumentOutline(paragraphs=[], tables=[])
        assert outline.paragraphs == []
        assert outline.tables == []


class TestDocumentListItem:
    """Tests for DocumentListItem model."""

    def test_create_document_list_item(self) -> None:
        item = DocumentListItem(
            name="report.docx",
            path="/documents/report.docx",
            size_kb=150.75,
            source_directory="/documents",
        )
        assert item.name == "report.docx"
        assert item.size_kb == 150.75

    def test_document_list_item_roundtrip(self) -> None:
        item = DocumentListItem(
            name="test.docx",
            path="/path/test.docx",
            size_kb=50.0,
            source_directory="/docs",
        )
        json_data = item.model_dump()
        restored = DocumentListItem(**json_data)
        assert restored.name == item.name
        assert restored.path == item.path


class TestCompoundHelpResult:
    """Tests for CompoundHelpResult model."""

    def test_overview_help_result(self) -> None:
        help_res = CompoundHelpResult(
            tool="word_document",
            actions={
                "create": CompoundActionHelp(
                    description="Create a new Word document.",
                    required={"filename": "str"},
                    optional={
                        "title": CompoundOptionalParam(type="str | None", default=None)
                    },
                )
            },
            aliases={"file_path": "filename"},
            hint="Pass action='<name>'.",
        )
        assert help_res.result_type == "compound_help"
        assert help_res.tool == "word_document"
        assert help_res.actions is not None
        assert "create" in help_res.actions


def test_every_response_model_has_active_runtime_usage() -> None:
    """Ensure 100% of BaseModel classes in response_models.py are referenced in src/word_mcp/."""
    defined_models = {
        name
        for name, obj in inspect.getmembers(rm, inspect.isclass)
        if issubclass(obj, BaseModel)
        and obj is not BaseModel
        and obj.__module__ == rm.__name__
    }
    assert defined_models

    referenced_names: set[str] = set()
    for py_file in SRC_DIR.rglob("*.py"):
        if py_file.name in {"response_models.py", "__init__.py"} and (
            py_file.parent.name == "models"
        ):
            continue
        tree = ast.parse(py_file.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Name):
                referenced_names.add(node.id)
            elif isinstance(node, ast.Attribute):
                referenced_names.add(node.attr)
            elif isinstance(node, ast.alias):
                referenced_names.add(node.name)

    # Also allow models used as nested field types inside another actively used model
    rm_tree = ast.parse(
        (SRC_DIR / "models" / "response_models.py").read_text(encoding="utf-8")
    )
    field_refs: dict[str, set[str]] = {}
    for node in rm_tree.body:
        if isinstance(node, ast.ClassDef) and node.name in defined_models:
            deps: set[str] = set()
            for base in node.bases:
                if isinstance(base, ast.Name) and base.id in defined_models:
                    deps.add(base.id)
            for child in ast.walk(node):
                if isinstance(child, ast.Name) and child.id in defined_models:
                    if child.id != node.name:
                        deps.add(child.id)
            field_refs[node.name] = deps

    active = defined_models & referenced_names
    changed = True
    while changed:
        changed = False
        for model_name in list(active):
            for dep in field_refs.get(model_name, set()):
                if dep not in active:
                    active.add(dep)
                    changed = True

    unused = sorted(defined_models - active)
    assert unused == [], f"Unused models in response_models.py: {unused}"


@pytest.mark.asyncio
@pytest.mark.parametrize(
    ("mode", "expected_count"),
    [("compound", 9), ("full", 40)],
)
async def test_fastmcp_emits_typed_output_schemas_for_all_tools(
    monkeypatch: pytest.MonkeyPatch, mode: str, expected_count: int
) -> None:
    """Live FastMCP introspection confirms 9/9 compound and 40/40 full typed outputSchemas."""
    monkeypatch.setenv("WORD_MCP_TOOLS", mode)
    server = create_server()
    tools = await server.list_tools()
    assert len(tools) == expected_count

    compound_groups = {
        "word_document",
        "word_content",
        "word_format",
        "word_protection",
        "word_footnote",
        "word_property",
    }

    for tool in tools:
        schema = tool.output_schema
        assert isinstance(schema, dict), f"{tool.name} missing output_schema"
        assert schema != {"additionalProperties": True, "type": "object"}, (
            f"{tool.name} emitted open generic object schema"
        )
        assert schema.get("type") == "object"
        props = schema.get("properties")
        assert isinstance(props, dict) and props, f"{tool.name} has empty properties"

        if mode == "compound" and tool.name in compound_groups:
            assert schema.get("x-fastmcp-wrap-result") is True
            assert "result" in props
            result_schema = props["result"]
            assert "oneOf" in result_schema
            assert len(result_schema["oneOf"]) >= 3
        else:
            assert not schema.get("x-fastmcp-wrap-result")


@pytest.mark.asyncio
async def test_server_call_tool_serialization_has_no_pydantic_warnings(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Verify full and compound server.call_tool emit zero Pydantic serialization warnings."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "schema_live.docx"
    doc = Document()
    doc.add_heading("Title", level=1)
    doc.add_paragraph("Body paragraph.")
    doc.save(doc_path)

    # Full mode: unwrapped structured_content on success and full OperationError on error
    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    full_server = create_server()
    with warnings.catch_warnings(record=True) as full_warnings:
        warnings.simplefilter("always")
        info_res = await full_server.call_tool(
            "get_document_info", {"filename": str(doc_path)}
        )
        outline_res = await full_server.call_tool(
            "get_document_outline", {"filename": str(doc_path)}
        )
        list_res = await full_server.call_tool(
            "list_available_documents", {"directory": str(tmp_path)}
        )
        err_res = await full_server.call_tool(
            "get_document_info", {"filename": str(tmp_path / "missing.docx")}
        )

    pydantic_warnings = [
        w
        for w in full_warnings
        if "PydanticSerializationUnexpectedValue" in str(w.message)
        or "Pydantic serializer warnings" in str(w.message)
    ]
    assert pydantic_warnings == []

    assert info_res.structured_content is not None
    assert info_res.structured_content["status"] == "success"
    assert info_res.structured_content["properties"]["filename"] == "schema_live.docx"
    assert outline_res.structured_content is not None
    assert "paragraphs" in outline_res.structured_content
    assert "status" not in outline_res.structured_content
    assert list_res.structured_content is not None
    assert list_res.structured_content["pagination"]["total"] == 1
    assert err_res.structured_content is not None
    assert err_res.structured_content["status"] == "error"
    assert err_res.structured_content["error_type"] == "file_not_found"
    assert err_res.structured_content["suggestion"]

    # Compound mode: wrapped {"result": ...} on group tools, unwrapped on batch tools
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    compound_server = create_server()
    with warnings.catch_warnings(record=True) as compound_warnings:
        warnings.simplefilter("always")
        help_res = await compound_server.call_tool("word_document", {"action": "help"})
        doc_res = await compound_server.call_tool(
            "word_document",
            {"action": "info", "params": {"filename": str(doc_path)}},
        )
        doc_err = await compound_server.call_tool(
            "word_document",
            {
                "action": "info",
                "params": {"filename": str(tmp_path / "missing.docx")},
            },
        )

    compound_pydantic_warnings = [
        w
        for w in compound_warnings
        if "PydanticSerializationUnexpectedValue" in str(w.message)
        or "Pydantic serializer warnings" in str(w.message)
    ]
    assert compound_pydantic_warnings == []

    assert help_res.structured_content is not None
    assert "result" in help_res.structured_content
    assert help_res.structured_content["result"]["result_type"] == "compound_help"
    assert doc_res.structured_content is not None
    assert doc_res.structured_content["result"]["result_type"] == "document_info"
    assert doc_err.structured_content is not None
    assert doc_err.structured_content["result"]["result_type"] == "error"
    assert doc_err.structured_content["result"]["error_type"] == "file_not_found"
