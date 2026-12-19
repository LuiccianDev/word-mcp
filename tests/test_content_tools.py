"""Tests for the content_tools module."""

from collections.abc import Generator
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest
from docx import Document
from PIL import Image

from word_mcp.core.content import core_batch_edit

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


def test_core_batch_edit_dispatches_all_actions_and_style_fallback() -> None:
    """core_batch_edit dispatches all four actions and falls back to Normal on unknown style."""
    doc = Document()
    doc.add_paragraph("First alpha")
    doc.add_paragraph("Second")
    doc.add_paragraph("Third")

    result = core_batch_edit(
        doc,
        [
            {"op": "replace_text", "old_text": "alpha", "new_text": "omega"},
            {"op": "replace_paragraph", "paragraph_index": 1, "text": "Second edited"},
            {
                "op": "insert_after_paragraph",
                "paragraph_index": 1,
                "text": "Inserted fallback",
                "style": "NonExistentStyleXYZ",
            },
            {"op": "delete_paragraph", "paragraph_index": 3},
        ],
    )

    assert result["applied_count"] == 4
    assert result["operations"] == [
        {"op": "replace_text", "replacements": 1},
        {"op": "replace_paragraph", "paragraph_index": 1},
        {"op": "insert_after_paragraph", "paragraph_index": 1},
        {"op": "delete_paragraph", "paragraph_index": 3},
    ]
    assert [p.text for p in doc.paragraphs] == [
        "First omega",
        "Second edited",
        "Inserted fallback",
    ]
    assert doc.paragraphs[2].style.name == "Normal"


def test_core_batch_edit_validation_and_index_errors() -> None:
    """core_batch_edit rejects malformed operations upfront and checks live paragraph bounds."""
    doc = Document()
    doc.add_paragraph("Only paragraph")

    with pytest.raises(ValueError, match="non-empty list"):
        core_batch_edit(doc, [])

    with pytest.raises(ValueError, match="must be a dict"):
        core_batch_edit(doc, ["not-a-dict"])  # type: ignore[list-item]

    with pytest.raises(ValueError, match="missing required keys"):
        core_batch_edit(doc, [{"op": "replace_paragraph", "paragraph_index": 0}])

    with pytest.raises(ValueError, match="integer paragraph_index"):
        core_batch_edit(doc, [{"op": "delete_paragraph", "paragraph_index": True}])

    with pytest.raises(ValueError, match="non-empty old_text"):
        core_batch_edit(doc, [{"op": "replace_text", "old_text": "", "new_text": "x"}])

    with pytest.raises(IndexError):
        core_batch_edit(
            doc, [{"op": "replace_paragraph", "paragraph_index": 5, "text": "boom"}]
        )

    with pytest.raises(IndexError):
        core_batch_edit(
            doc,
            [{"op": "insert_after_paragraph", "paragraph_index": 5, "text": "boom"}],
        )
