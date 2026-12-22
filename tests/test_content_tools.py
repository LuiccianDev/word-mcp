"""Tests for the content_tools module."""

from collections.abc import Generator
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest
from docx import Document
from PIL import Image

# Assuming content_tools.py is in src/word_mcp/tools
from word_mcp.tools import content_tools


@pytest.fixture  # type: ignore[misc]
def temp_docx_file(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is a test document.")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_heading(temp_docx_file: str) -> None:
    """Test adding a heading to a document."""
    result = await content_tools.add_heading(temp_docx_file, "Test Heading", level=1)
    assert result["status"] == "success"
    assert "Heading" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_paragraph(temp_docx_file: str) -> None:
    """Test adding a paragraph to a document."""
    result = await content_tools.add_paragraph(
        temp_docx_file, "This is a new paragraph."
    )
    assert result["status"] == "success"
    assert "Paragraph" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_table(temp_docx_file: str) -> None:
    """Test adding a table to a document."""
    result = await content_tools.add_table(temp_docx_file, rows=2, cols=3)
    assert result["status"] == "success"
    assert "Table" in result["message"]
    assert "2 rows" in result["message"]
    assert "3 columns" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_picture_with_patch(temp_docx_file: str, tmp_path: Path) -> None:
    """Test adding a picture using patch."""

    image_path = tmp_path / "test_image.png"
    image = Image.new("RGB", (100, 100), color="red")
    image.save(image_path)

    with patch("word_mcp.tools.content_tools.core_add_picture") as mock_core:
        with patch("word_mcp.tools.content_tools.document_context") as mock_ctx:
            mock_doc = MagicMock()
            mock_ctx.return_value.__enter__.return_value = mock_doc
            mock_core.return_value = {
                "image_name": "test_image.png",
                "image_path": str(image_path),
                "width_inches": None,
            }

            result = await content_tools.add_picture(temp_docx_file, str(image_path))

            mock_core.assert_called_once()
            args, kwargs = mock_core.call_args
            assert args[0] == mock_doc
            assert Path(args[1]).resolve() == Path(image_path).resolve()
            # Handle both positional and keyword width
            actual_width = args[2] if len(args) > 2 else kwargs.get("width")
            assert actual_width is None
            assert result["status"] == "success"


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_page_break(temp_docx_file: str) -> None:
    """Test adding a page break to a document."""
    result = await content_tools.add_page_break(temp_docx_file)
    assert result["status"] == "success"
    assert "Page break" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_table_of_contents(temp_docx_file: str) -> None:
    """Test adding a table of contents to a document."""
    await content_tools.add_heading(temp_docx_file, "TOC Heading", 1)
    result = await content_tools.add_table_of_contents(temp_docx_file)
    assert result["status"] == "success"
    assert "Table of Contents" in result["message"] or "TOC" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_delete_paragraph(temp_docx_file: str) -> None:
    """Test deleting a paragraph from a document."""
    await content_tools.add_paragraph(temp_docx_file, "Paragraph to be deleted.")
    result = await content_tools.delete_paragraph(
        temp_docx_file, 1
    )  # Delete the second paragraph
    assert result["status"] == "success"
    assert "Paragraph" in result["message"] and "deleted" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_search_and_replace(temp_docx_file: str) -> None:
    """Test searching and replacing text in a document."""
    result = await content_tools.search_and_replace(temp_docx_file, "test", "sample")
    assert result["status"] == "success"
    assert "Replaced" in result["message"] or "occurrences" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_search_and_replace_zero_matches_does_not_rewrite_file(
    temp_docx_file: str,
) -> None:
    """Zero-match search_and_replace must fail without rewriting disk or changing mtime."""
    doc_path = Path(temp_docx_file)
    stat_before = doc_path.stat()
    bytes_before = doc_path.read_bytes()

    with patch("word_mcp.core.document_context.atomic_write_target") as mock_atomic:
        result = await content_tools.search_and_replace(
            temp_docx_file, "nonexistent_token_xyz", "replacement"
        )

    assert result["status"] == "error"
    assert result["error_type"] == "validation"
    mock_atomic.assert_not_called()
    assert doc_path.stat().st_mtime_ns == stat_before.st_mtime_ns
    assert doc_path.read_bytes() == bytes_before


@pytest.mark.asyncio  # type: ignore[misc]
async def test_batch_edit_document_applies_ops_and_rejects_invalid(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test atomic multi-operation batch_edit and upfront validation."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "batch_edit.docx"
    doc = Document()
    doc.add_paragraph("Alpha")
    doc.add_paragraph("Beta")
    doc.add_paragraph("Gamma")
    doc.save(doc_path)

    res = await content_tools.batch_edit_document(
        str(doc_path),
        operations=[
            {"op": "replace_text", "old_text": "Alpha", "new_text": "Alpha One"},
            {"op": "replace_paragraph", "paragraph_index": 1, "text": "Beta Two"},
            {
                "op": "insert_after_paragraph",
                "paragraph_index": 1,
                "text": "Inserted",
            },
            {"op": "delete_paragraph", "paragraph_index": 3},
        ],
    )
    assert res["status"] == "success"
    assert res["applied_count"] == 4

    updated = Document(doc_path)
    assert [p.text for p in updated.paragraphs] == [
        "Alpha One",
        "Beta Two",
        "Inserted",
    ]

    bad = await content_tools.batch_edit_document(
        str(doc_path),
        operations=[
            {"op": "replace_text", "old_text": "Alpha One", "new_text": "Changed"},
            {"op": "unknown_op"},
        ],
    )
    assert bad["status"] == "error"
    # Document must remain untouched when upfront validation fails
    after_bad = Document(doc_path)
    assert after_bad.paragraphs[0].text == "Alpha One"

    bad_type = await content_tools.batch_edit_document(
        str(doc_path),
        operations=[{"op": ["unhashable"]}],
    )
    assert bad_type["status"] == "error"

    bad_idx = await content_tools.batch_edit_document(
        str(doc_path),
        operations=[{"op": "delete_paragraph", "paragraph_index": None}],
    )
    assert bad_idx["status"] == "error"


@pytest.mark.asyncio  # type: ignore[misc]
async def test_search_and_replace_suggestion_respects_tool_mode(
    temp_docx_file: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test search_and_replace no-match suggestion adapts to compound vs full mode."""
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    res_compound = await content_tools.search_and_replace(
        temp_docx_file, "nonexistent-needle", "replacement"
    )
    assert res_compound["status"] == "error"
    assert res_compound["error_type"] == "validation"
    assert res_compound["recoverable"] is True
    assert "word_document" in res_compound["suggestion"]
    assert "find_text" in res_compound["suggestion"]
    assert "find_text_in_document" not in res_compound["suggestion"]

    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    res_full = await content_tools.search_and_replace(
        temp_docx_file, "nonexistent-needle", "replacement"
    )
    assert res_full["status"] == "error"
    assert "find_text_in_document" in res_full["suggestion"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_paragraph_index_errors_on_empty_and_nonempty_document(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test empty documents report 'Document contains no paragraphs' instead of '(0--1)'."""
    from word_mcp.core.document import core_get_paragraph_text
    from word_mcp.core.footnotes import core_add_endnote, core_add_footnote
    from word_mcp.core.formatting import core_format_text
    from word_mcp.core.links import core_add_bookmark, core_add_hyperlink

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    empty_path = tmp_path / "empty.docx"
    Document().save(empty_path)

    del_res = await content_tools.delete_paragraph(str(empty_path), 0)
    assert del_res["status"] == "error"
    assert del_res["error_type"] == "validation"
    assert del_res["recoverable"] is True
    assert "Document contains no paragraphs" in del_res["message"]
    assert "(0--1)" not in del_res["message"]

    for op in (
        {"op": "replace_paragraph", "paragraph_index": 0, "text": "x"},
        {"op": "insert_after_paragraph", "paragraph_index": 0, "text": "x"},
    ):
        batch_res = await content_tools.batch_edit_document(
            str(empty_path), operations=[op]
        )
        assert batch_res["status"] == "error"
        assert "Document contains no paragraphs" in batch_res["message"]
        assert "(0--1)" not in batch_res["message"]

    empty_doc = Document()
    for fn in (
        lambda: core_get_paragraph_text(empty_doc, 0),
        lambda: core_format_text(empty_doc, 0, 0, 1, bold=True),
        lambda: core_add_bookmark(empty_doc, 0, "bm"),
        lambda: core_add_hyperlink(empty_doc, 0, "link", url="https://example.com"),
        lambda: core_add_footnote(empty_doc, 0, "note"),
        lambda: core_add_endnote(empty_doc, 0, "note"),
    ):
        with pytest.raises(IndexError, match="Document contains no paragraphs"):
            fn()

    one_para_doc = Document()
    one_para_doc.add_paragraph("Only paragraph")
    with pytest.raises(IndexError, match=r"Paragraph index 2 is out of range \(0-0\)"):
        core_get_paragraph_text(one_para_doc, 2)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_picture_unrecognized_image_returns_structured_error(
    temp_docx_file: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test invalid image data maps UnrecognizedImageError to document_processing."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    bad_image = tmp_path / "corrupt.png"
    bad_image.write_bytes(b"not a real image")

    result = await content_tools.add_picture(temp_docx_file, str(bad_image))
    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert result["recoverable"] is True
    assert isinstance(result["message"], str) and result["message"].strip() != ""
    assert isinstance(result["suggestion"], str) and result["suggestion"].strip() != ""


from word_mcp.core.content import core_find_and_replace_text


def test_find_and_replace_deduplicates_merged_and_nested_cells() -> None:
    """Replacing text where new_text contains old_text runs once per merged cell."""
    doc = Document()

    # Horizontal 1x5 merged cell
    t_horiz = doc.add_table(rows=1, cols=5)
    t_horiz.cell(0, 0).merge(t_horiz.cell(0, 4)).text = "SPAN_HEADER"

    # Vertical 3x1 and rectangular 2x2 merged cells
    t_mixed = doc.add_table(rows=3, cols=3)
    t_mixed.cell(0, 0).merge(t_mixed.cell(2, 0)).text = "VERT_SPAN_HEADER"
    t_mixed.cell(0, 1).merge(t_mixed.cell(1, 2)).text = "RECT_SPAN_HEADER"
    t_mixed.cell(2, 1).text = "UNMERGED"
    t_mixed.cell(2, 2).text = "PLAIN"

    # Nested table with merged cells inside a 1x3 merged outer cell
    t_outer = doc.add_table(rows=1, cols=3)
    outer_cell = t_outer.cell(0, 0).merge(t_outer.cell(0, 2))
    outer_cell.text = "OUTER_SPAN_HEADER"
    t_inner = outer_cell.add_table(rows=2, cols=2)
    t_inner.cell(0, 0).merge(t_inner.cell(0, 1)).text = "INNER_SPAN_HEADER"
    t_inner.cell(1, 0).text = "KEEP"
    t_inner.cell(1, 1).text = "STAY"

    # new_text contains old_text: without deduplication this would repeat replacements
    count = core_find_and_replace_text(doc, "SPAN_HEADER", "SPAN_HEADER_V2")

    assert count == 5
    assert t_horiz.cell(0, 0).text == "SPAN_HEADER_V2"
    assert t_mixed.cell(0, 0).text == "VERT_SPAN_HEADER_V2"
    assert t_mixed.cell(0, 1).text == "RECT_SPAN_HEADER_V2"
    assert t_mixed.cell(2, 1).text == "UNMERGED"
    assert outer_cell.paragraphs[0].text == "OUTER_SPAN_HEADER_V2"
    assert t_inner.cell(0, 0).text == "INNER_SPAN_HEADER_V2"
    assert t_inner.cell(1, 0).text == "KEEP"
