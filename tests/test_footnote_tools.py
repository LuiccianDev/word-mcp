"""Tests for the footnote_tools module."""

from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document

# Assuming footnote_tools.py is in src/word_mcp/tools
from word_mcp.tools import footnote_tools


@pytest.fixture  # type: ignore[misc]
def temp_docx_file(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is a paragraph for testing footnotes.")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_footnote_to_document(temp_docx_file: str) -> None:
    """Test adding a footnote to a document."""
    result = await footnote_tools.add_footnote_to_document(
        temp_docx_file, 0, "This is a test footnote."
    )
    assert "Footnote" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_endnote_to_document(temp_docx_file: str) -> None:
    """Test adding an endnote to a document."""
    result = await footnote_tools.add_endnote_to_document(
        temp_docx_file, 0, "This is a test endnote."
    )
    assert "Endnote" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_footnotes_to_endnotes_in_document(temp_docx_file: str) -> None:
    """Test converting footnotes to endnotes."""
    # First, add a footnote to convert
    await footnote_tools.add_footnote_to_document(
        temp_docx_file, 0, "A footnote to be converted."
    )
    result = await footnote_tools.convert_footnotes_to_endnotes_in_document(
        temp_docx_file
    )
    # This is a simplified check; a real test would inspect the document more deeply
    assert (
        "Converted" in result["message"]
        or "No footnote references found" in result["message"]
    )


def test_multiple_footnotes_endnotes_and_custom_formatting() -> None:
    """Test adding multiple footnotes/endnotes and reformatting all footnote entries."""
    from docx.shared import Pt

    from word_mcp.core.footnotes import (
        core_add_endnote,
        core_add_footnote,
        core_customize_footnote_formatting,
        find_footnote_references,
        get_format_symbols,
    )

    doc = Document()
    for idx in range(5):
        doc.add_paragraph(f"Body paragraph {idx}")

    core_add_footnote(doc, 0, "First footnote")
    core_add_footnote(doc, 2, "Second footnote")
    core_add_footnote(doc, 4, "Third footnote")

    footnote_headers = [p for p in doc.paragraphs if p.text.startswith("Footnotes:")]
    assert len(footnote_headers) == 1

    refs = find_footnote_references(doc)
    assert len(refs) == 3

    symbols = get_format_symbols("i, ii, iii", len(refs))
    formatted = core_customize_footnote_formatting(
        doc,
        refs,
        symbols,
        start_number=1,
        font_name="Georgia",
        font_size=9,
    )
    assert formatted == 3

    header_idx = next(
        i for i, p in enumerate(doc.paragraphs) if p.text.startswith("Footnotes:")
    )
    assert doc.paragraphs[header_idx + 1].text == "i First footnote"
    assert doc.paragraphs[header_idx + 2].text == "ii Second footnote"
    assert doc.paragraphs[header_idx + 3].text == "iii Third footnote"
    assert doc.paragraphs[header_idx + 1].runs[0].font.name == "Georgia"
    assert doc.paragraphs[header_idx + 1].runs[0].font.size == Pt(9)

    # Verify superscript references in body paragraphs were updated
    assert doc.paragraphs[0].runs[-1].text == "i"
    assert doc.paragraphs[2].runs[-1].text == "ii"
    assert doc.paragraphs[4].runs[-1].text == "iii"

    # Add multiple endnotes and verify single Endnotes header
    core_add_endnote(doc, 1, "First endnote")
    core_add_endnote(doc, 3, "Second endnote")
    endnote_headers = [p for p in doc.paragraphs if p.text == "Endnotes:"]
    assert len(endnote_headers) == 1
    assert doc.paragraphs[-2].text == "* First endnote"
    assert doc.paragraphs[-1].text == "* Second endnote"
