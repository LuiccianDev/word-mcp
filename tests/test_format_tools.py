"""Tests for the format_tools module."""

from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document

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


def test_apply_table_style_propagates_exceptions() -> None:
    """Test apply_table_style no longer swallows ValueError, KeyError, or OSError."""
    from unittest.mock import patch

    from word_mcp.core.tables import apply_table_style

    doc = Document()
    table = doc.add_table(rows=1, cols=1)

    for exc in (ValueError("bad border"), KeyError("missing_key"), OSError("io fail")):
        with patch("word_mcp.core.tables._apply_border_style", side_effect=exc):
            with pytest.raises(type(exc)):
                apply_table_style(table, border_style="single")


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_table_propagates_root_cause_error(
    temp_docx_file_with_content: str,
) -> None:
    """Test format_table includes root-cause error details when apply_table_style fails."""
    from unittest.mock import patch

    with patch(
        "word_mcp.core.tables._apply_border_style",
        side_effect=ValueError("invalid border specification"),
    ):
        result = await format_tools.format_table(
            temp_docx_file_with_content, 0, border_style="single"
        )

    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert result["recoverable"] is True
    assert "invalid border specification" in result["message"]
