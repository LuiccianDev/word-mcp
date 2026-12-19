"""Tests for the format_tools module."""

import logging
from collections.abc import Generator
from pathlib import Path
from typing import Any

import pytest
from docx import Document

# Assuming format_tools.py is in src/word_mcp/tools
from word_mcp.core import tables as core_tables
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


def test_apply_table_style_logs_warning_on_failure(
    monkeypatch: pytest.MonkeyPatch,
    capture_logger: Any,
) -> None:
    """apply_table_style emits a WARNING and returns False on formatting errors."""
    doc = Document()
    table = doc.add_table(rows=2, cols=2)

    def fail_border(_table: Any, _border_style: str) -> None:
        raise ValueError("bad border xml")

    monkeypatch.setattr(core_tables, "_apply_border_style", fail_border)

    with capture_logger("word_mcp.core.tables", logging.WARNING) as records:
        ok = core_tables.apply_table_style(table, border_style="single")

    assert ok is False
    warnings = [r for r in records if r.levelno == logging.WARNING]
    assert len(warnings) == 1
    msg = warnings[0].getMessage()
    assert "single" in msg
    assert "ValueError" in msg


def test_apply_shading_logs_debug_with_cell_coordinates(
    monkeypatch: pytest.MonkeyPatch,
    capture_logger: Any,
) -> None:
    """_apply_shading emits a DEBUG log with (row, col) and exception type on error."""
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    orig_parse_xml = core_tables.parse_xml

    def fail_second_cell(xml: str) -> Any:
        if "00FF00" in xml:
            raise ValueError("malformed shading")
        return orig_parse_xml(xml)

    monkeypatch.setattr(core_tables, "parse_xml", fail_second_cell)

    with capture_logger("word_mcp.core.tables", logging.DEBUG) as records:
        core_tables._apply_shading(table, [["#FF0000", "#00FF00"], [None, None]])

    debug_records = [r for r in records if r.levelno == logging.DEBUG]
    assert len(debug_records) == 1
    msg = debug_records[0].getMessage()
    assert "(0, 1)" in msg
    assert "ValueError" in msg
