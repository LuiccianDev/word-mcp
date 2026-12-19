"""Tests for the format_tools module."""

from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt, RGBColor

from word_mcp.core.formatting import core_format_text

# Assuming format_tools.py is in src/word_mcp/tools
from word_mcp.tools import format_tools


@pytest.fixture  # type: ignore[misc]
def temp_docx_file_with_content(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file with content for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is a test paragraph for formatting.")
    doc.add_table(rows=2, cols=2, style="Table Grid")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_text(temp_docx_file_with_content: str) -> None:
    """Test formatting a range of text in a paragraph."""
    result = await format_tools.format_text(
        temp_docx_file_with_content, 0, 5, 7, bold=True, italic=True
    )
    assert result["status"] == "success"


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_table(temp_docx_file_with_content: str) -> None:
    """Test formatting a table."""
    result = await format_tools.format_table(
        temp_docx_file_with_content, 0, has_header_row=True, border_style="single"
    )
    assert result["status"] == "success"


def test_core_format_text_segments_multi_run_preserving_sibling_styles() -> None:
    """Formatting a span across multiple runs preserves sibling styles and merges overrides."""
    doc = Document()
    para = doc.add_paragraph()
    r1 = para.add_run("Hello ")
    r1.bold = True
    r1.font.color.rgb = RGBColor(255, 0, 0)
    r2 = para.add_run("world")
    r2.italic = True
    r2.font.name = "Georgia"
    r3 = para.add_run(" today!")
    r3.font.size = Pt(11)

    # Paragraph text: "Hello world today!" (len=18), target [3:14] -> "lo world to"
    res = core_format_text(
        doc,
        paragraph_index=0,
        start_pos=3,
        end_pos=14,
        underline=True,
        font_size=14,
        color="#0000FF",
    )

    assert res["paragraph_index"] == 0
    assert res["text_formatted"] == "lo world to"
    assert res["formatting_applied"] == {
        "underline": True,
        "color": "#0000FF",
        "font_size": 14,
    }

    runs = doc.paragraphs[0].runs
    assert [r.text for r in runs] == ["Hel", "lo ", "world", " to", "day!"]

    # Prefix outside target retains original bold + red without underline
    assert runs[0].bold is True
    assert runs[0].font.color.rgb == RGBColor(255, 0, 0)
    assert runs[0].underline is None

    # First overlapped slice retains bold and applies overrides
    assert runs[1].bold is True
    assert runs[1].underline is True
    assert runs[1].font.size == Pt(14)
    assert runs[1].font.color.rgb == RGBColor(0, 0, 255)

    # Middle overlapped run retains italic + Georgia and applies overrides
    assert runs[2].italic is True
    assert runs[2].font.name == "Georgia"
    assert runs[2].underline is True
    assert runs[2].font.size == Pt(14)

    # Trailing overlapped slice applies overrides while suffix preserves original 11pt
    assert runs[3].underline is True
    assert runs[3].font.size == Pt(14)
    assert runs[4].underline is None
    assert runs[4].font.size == Pt(11)


def test_core_format_text_validates_bounds() -> None:
    """Out-of-range paragraph indices and invalid text slices raise expected errors."""
    doc = Document()
    doc.add_paragraph("Sample")

    with pytest.raises(IndexError):
        core_format_text(doc, paragraph_index=2, start_pos=0, end_pos=2, bold=True)

    with pytest.raises(ValueError):
        core_format_text(doc, paragraph_index=0, start_pos=4, end_pos=4, bold=True)

    with pytest.raises(ValueError):
        core_format_text(doc, paragraph_index=0, start_pos=0, end_pos=99, bold=True)
