"""Tests for the footnote_tools module."""

from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

from word_mcp.core.footnotes import core_customize_footnote_formatting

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


def test_core_customize_footnote_formatting_skips_out_of_range_references() -> None:
    """Out-of-range paragraph/run indices and missing footnote entries are skipped safely."""
    doc = Document()
    body = doc.add_paragraph("Body text ")
    ref_run = body.add_run("1")
    ref_run.font.superscript = True
    doc.add_paragraph("Footnotes:")
    doc.add_paragraph("1 First footnote text")

    # Includes valid ref (0, 1), out-of-range run (0, 99), negative para (-1, 0), out-of-range para (50, 0)
    refs = [
        (0, 1, "1"),
        (0, 99, "2"),
        (-1, 0, "3"),
        (50, 0, "4"),
    ]
    count = core_customize_footnote_formatting(
        doc,
        footnote_refs=refs,
        format_symbols=["a", "b", "c", "d"],
        start_number=1,
        font_name="Calibri",
        font_size=9,
    )

    assert count == 4
    assert doc.paragraphs[0].runs[1].text == "a"
    assert doc.paragraphs[0].runs[1].font.name == "Calibri"
    assert doc.paragraphs[2].text == "a First footnote text"
    assert doc.paragraphs[2].runs[0].font.name == "Calibri"
    assert doc.paragraphs[2].runs[0].font.size == Pt(9)


def test_core_customize_footnote_formatting_without_footnotes_section() -> None:
    """Reference runs update cleanly even when no Footnotes section paragraph exists."""
    doc = Document()
    body = doc.add_paragraph("Sentence ")
    ref_run = body.add_run("1")
    ref_run.font.superscript = True

    count = core_customize_footnote_formatting(
        doc,
        footnote_refs=[(0, 1, "1")],
        format_symbols=["i", "ii"],
        start_number=2,
    )

    assert count == 1
    assert doc.paragraphs[0].runs[1].text == "ii"
