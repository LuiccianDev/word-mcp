"""Tests for the content_tools module."""

from collections.abc import Generator
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest
from docx import Document
from docx.shared import Inches, Pt
from PIL import Image

from word_mcp.core.content import (
    core_add_heading,
    core_add_paragraph,
    core_add_picture,
    core_add_table_of_contents,
    core_batch_edit,
    core_delete_paragraph,
    core_find_and_replace_text,
)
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


def test_core_batch_edit_validation_edge_cases() -> None:
    """Test core_batch_edit upfront validation for empty, non-dict, missing keys, and empty old_text."""
    doc = Document()
    doc.add_paragraph("First paragraph")

    with pytest.raises(ValueError, match="non-empty list"):
        core_batch_edit(doc, [])

    with pytest.raises(ValueError, match="non-empty list"):
        core_batch_edit(doc, "not-a-list")  # type: ignore[arg-type]

    with pytest.raises(ValueError, match="must be a dict"):
        core_batch_edit(doc, ["not-a-dict"])  # type: ignore[list-item]

    with pytest.raises(ValueError, match="missing required keys"):
        core_batch_edit(doc, [{"op": "replace_text", "old_text": "First"}])

    with pytest.raises(ValueError, match="integer paragraph_index"):
        core_batch_edit(doc, [{"op": "delete_paragraph", "paragraph_index": True}])

    with pytest.raises(ValueError, match="non-empty old_text"):
        core_batch_edit(
            doc, [{"op": "replace_text", "old_text": "", "new_text": "Replacement"}]
        )


def test_core_batch_edit_index_bounds_and_insert_styles() -> None:
    """Test out-of-range indices and valid/missing styles in core_batch_edit."""
    doc = Document()
    doc.add_paragraph("Paragraph 0")
    doc.add_paragraph("Paragraph 1")

    # Out-of-range replace_paragraph
    with pytest.raises(IndexError, match="out of range"):
        core_batch_edit(
            doc, [{"op": "replace_paragraph", "paragraph_index": -1, "text": "Bad"}]
        )
    with pytest.raises(IndexError, match="out of range"):
        core_batch_edit(
            doc, [{"op": "replace_paragraph", "paragraph_index": 5, "text": "Bad"}]
        )

    # Out-of-range insert_after_paragraph
    with pytest.raises(IndexError, match="out of range"):
        core_batch_edit(
            doc,
            [{"op": "insert_after_paragraph", "paragraph_index": -1, "text": "Bad"}],
        )
    with pytest.raises(IndexError, match="out of range"):
        core_batch_edit(
            doc,
            [{"op": "insert_after_paragraph", "paragraph_index": 10, "text": "Bad"}],
        )

    # Valid style and missing style fallback to Normal
    result = core_batch_edit(
        doc,
        [
            {
                "op": "insert_after_paragraph",
                "paragraph_index": 0,
                "text": "Styled heading",
                "style": "Heading 1",
            },
            {
                "op": "insert_after_paragraph",
                "paragraph_index": 1,
                "text": "Fallback normal",
                "style": "NonExistentStyleXYZ",
            },
        ],
    )
    assert result["applied_count"] == 2
    assert doc.paragraphs[1].text == "Styled heading"
    assert doc.paragraphs[1].style.name == "Heading 1"
    assert doc.paragraphs[2].text == "Fallback normal"
    assert doc.paragraphs[2].style.name == "Normal"


def test_core_add_heading_and_paragraph_style_fallbacks() -> None:
    """Test style fallback paths in core_add_heading and core_add_paragraph."""
    # Real document with Title style deleted triggers KeyError in doc.add_heading(..., level=0)
    doc_no_title = Document()
    doc_no_title.styles["Title"].delete()
    res_title = core_add_heading(doc_no_title, "Fallback Title", level=0)
    assert res_title["fallback_applied"] is True
    assert doc_no_title.paragraphs[-1].text == "Fallback Title"
    assert doc_no_title.paragraphs[-1].style.name == "Normal"
    assert doc_no_title.paragraphs[-1].runs[0].bold is True
    assert doc_no_title.paragraphs[-1].runs[0].font.size == Pt(12)

    # Verify fallback font sizes for levels 1 and 2 when add_heading raises KeyError/AttributeError
    doc_lvl = Document()
    with patch.object(doc_lvl, "add_heading", side_effect=KeyError("Heading 1")):
        res_h1 = core_add_heading(doc_lvl, "Fallback H1", level=1)
    assert res_h1["fallback_applied"] is True
    assert doc_lvl.paragraphs[-1].runs[0].font.size == Pt(16)

    with patch.object(doc_lvl, "add_heading", side_effect=AttributeError("styles")):
        res_h2 = core_add_heading(doc_lvl, "Fallback H2", level=2)
    assert res_h2["fallback_applied"] is True
    assert doc_lvl.paragraphs[-1].runs[0].font.size == Pt(14)

    # core_add_paragraph with valid style and missing style fallback
    doc_para = Document()
    res_valid = core_add_paragraph(doc_para, "Bulleted text", style="List Bullet")
    assert res_valid["style_applied"] == "List Bullet"
    assert doc_para.paragraphs[-1].style.name == "List Bullet"

    res_missing = core_add_paragraph(
        doc_para, "Missing style text", style="NonExistentStyleXYZ"
    )
    assert res_missing["style_applied"] == "Normal"
    assert res_missing["style_requested_missing"] == "NonExistentStyleXYZ"
    assert doc_para.paragraphs[-1].style.name == "Normal"


def test_core_find_and_replace_text_in_tables_and_empty_search() -> None:
    """Test text replacement inside table cells and rejection of empty search text."""
    doc = Document()
    doc.add_paragraph("Body token here.")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Cell token A"
    table.cell(1, 1).text = "Cell token B"

    count = core_find_and_replace_text(doc, "token", "VALUE")
    assert count == 3
    assert doc.paragraphs[0].text == "Body VALUE here."
    assert table.cell(0, 0).text == "Cell VALUE A"
    assert table.cell(1, 1).text == "Cell VALUE B"

    with pytest.raises(ValueError, match="cannot be empty"):
        core_find_and_replace_text(doc, "", "VALUE")


def test_core_add_picture_real_image_with_and_without_width(tmp_path: Path) -> None:
    """Test real image insertion via core_add_picture with and without explicit width."""
    image_path = tmp_path / "real_image.png"
    Image.new("RGB", (64, 32), color="blue").save(image_path)

    doc = Document()
    res_default = core_add_picture(doc, str(image_path))
    assert res_default["image_name"] == "real_image.png"
    assert res_default["width_inches"] is None
    assert len(doc.inline_shapes) == 1

    res_sized = core_add_picture(doc, str(image_path), width=2.0)
    assert res_sized["width_inches"] == 2.0
    assert len(doc.inline_shapes) == 2
    assert doc.inline_shapes[1].width == Inches(2.0)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_picture_tool_real_insertion(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test content_tools.add_picture end-to-end with a real PNG and width."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "with_image.docx"
    Document().save(doc_path)

    image_path = tmp_path / "tool_image.png"
    Image.new("RGB", (40, 40), color="green").save(image_path)

    result = await content_tools.add_picture(str(doc_path), str(image_path), width=1.5)
    assert result["status"] == "success"

    saved = Document(doc_path)
    assert len(saved.inline_shapes) == 1
    assert saved.inline_shapes[0].width == Inches(1.5)


def test_core_delete_paragraph_out_of_range_and_toc_edge_cases() -> None:
    """Test core_delete_paragraph bounds and core_add_table_of_contents idempotent updateFields."""
    doc = Document()
    doc.add_paragraph("Only paragraph")

    with pytest.raises(IndexError, match="out of range"):
        core_delete_paragraph(doc, -1)
    with pytest.raises(IndexError, match="out of range"):
        core_delete_paragraph(doc, 1)

    # Calling TOC twice covers missing TOC Heading style and existing w:updateFields
    res1 = core_add_table_of_contents(doc, title="TOC 1", max_level=2, page_break=False)
    res2 = core_add_table_of_contents(doc, title="TOC 2", max_level=3, page_break=True)
    assert res1["max_level"] == 2
    assert res2["max_level"] == 3
