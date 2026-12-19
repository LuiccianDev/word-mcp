"""Tests for the document_tools module."""

import os
from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document

# Assuming document_tools.py is in src/word_mcp/tools
from word_mcp.core.document import core_find_text
from word_mcp.tools import document_tools
from word_mcp.utils.document_utils import (
    core_extract_document_text,
    iter_unique_table_cells,
)


@pytest.fixture  # type: ignore[misc]
def temp_docx_file(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is a test document.")
    doc.save(file_path)
    # Set allowed directory for testing
    os.environ["WORD_MCP_DIRS"] = str(tmp_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_create_document(tmp_path: Path) -> None:
    """Test creating a new document."""
    os.environ["WORD_MCP_DIRS"] = str(tmp_path)
    file_path = tmp_path / "new_document.docx"
    result = await document_tools.create_document(
        str(file_path), title="Test Title", author="Test Author"
    )
    assert result["status"] == "success"
    assert isinstance(result, dict)
    assert os.path.exists(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_info(temp_docx_file: str) -> None:
    """Test getting document information."""
    result = await document_tools.get_document_info(temp_docx_file)
    assert isinstance(result, dict)
    assert "title" in result["properties"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_text(temp_docx_file: str) -> None:
    """Test getting document text."""
    result = await document_tools.get_document_text(temp_docx_file)
    assert "This is a test" in result["text"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_outline(temp_docx_file: str) -> None:
    """Test getting document outline."""
    result = await document_tools.get_document_outline(temp_docx_file)
    assert isinstance(result, dict)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_list_available_documents(temp_docx_file: str, tmp_path: Path) -> None:
    """Test listing available documents."""
    result = await document_tools.list_available_documents()
    assert result["status"] == "success"
    assert len(result["documents"]) > 0


@pytest.mark.asyncio  # type: ignore[misc]
async def test_copy_document(temp_docx_file: str, tmp_path: Path) -> None:
    """Test copying a document."""
    dest_path = tmp_path / "copied_document.docx"
    result = await document_tools.copy_document(temp_docx_file, str(dest_path))
    assert result["status"] == "success"
    assert os.path.exists(dest_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_read_document_range_by_section_and_empty(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test reading a section by heading and handling missing sections or empty docs."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "sections.docx"
    doc = Document()
    doc.add_heading("Intro", level=1)
    doc.add_paragraph("First intro paragraph.")
    doc.add_paragraph("Second intro paragraph.")
    doc.add_heading("Details", level=1)
    doc.add_paragraph("Detail paragraph.")
    doc.save(doc_path)

    res = await document_tools.read_document_range(
        str(doc_path), section_heading="Intro"
    )
    assert res["status"] == "success"
    assert res["section_found"] is True
    assert [p["text"] for p in res["paragraphs"]] == [
        "Intro",
        "First intro paragraph.",
        "Second intro paragraph.",
    ]

    paginated = await document_tools.read_document_range(
        str(doc_path), section_heading="Intro", start_index=2
    )
    assert paginated["status"] == "success"
    assert [p["text"] for p in paginated["paragraphs"]] == ["Second intro paragraph."]

    missing = await document_tools.read_document_range(
        str(doc_path), section_heading="NonExistent"
    )
    assert missing["status"] == "success"
    assert missing["section_found"] is False
    assert missing["paragraphs"] == []

    empty_path = tmp_path / "empty.docx"
    Document().save(empty_path)
    empty_res = await document_tools.read_document_range(str(empty_path))
    assert empty_res["status"] == "success"
    assert empty_res["paragraphs"] == []
    assert empty_res["truncated"] is False


@pytest.mark.asyncio  # type: ignore[misc]
async def test_read_document_range_truncates_on_max_chars(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test max_chars cap sets truncated=True and next_index."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "large.docx"
    doc = Document()
    for i in range(10):
        doc.add_paragraph(f"Para {i}: " + ("x" * 90))
    doc.save(doc_path)

    res = await document_tools.read_document_range(
        str(doc_path), start_index=0, max_chars=220
    )
    assert res["status"] == "success"
    assert res["truncated"] is True
    assert len(res["paragraphs"]) >= 1
    assert res["next_index"] == res["paragraphs"][-1]["index"] + 1
    assert res["total_paragraphs"] == 10


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_tables_metadata_and_paginated_rows(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test table metadata inspection and row pagination."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "tables.docx"
    doc = Document()
    table = doc.add_table(rows=5, cols=2)
    table.rows[0].cells[0].text = "Name"
    table.rows[0].cells[1].text = "Score"
    for r in range(1, 5):
        table.rows[r].cells[0].text = f"Item {r}"
        table.rows[r].cells[1].text = str(r * 10)
    doc.save(doc_path)

    meta = await document_tools.get_document_tables(str(doc_path))
    assert meta["status"] == "success"
    assert meta["total_tables"] == 1
    assert meta["tables"][0]["row_count"] == 5
    assert meta["tables"][0]["col_count"] == 2
    assert meta["tables"][0]["headers"] == ["Name", "Score"]
    assert "rows" not in meta["tables"][0]

    page = await document_tools.get_document_tables(
        str(doc_path),
        table_index=0,
        include_rows=True,
        row_offset=1,
        row_limit=2,
    )
    assert page["status"] == "success"
    assert page["tables"][0]["rows"] == [["Item 1", "10"], ["Item 2", "20"]]
    assert page["tables"][0]["truncated"] is True

    bad_idx = await document_tools.get_document_tables(str(doc_path), table_index=99)
    assert bad_idx["status"] == "error"


def test_merged_cells_deduplicated_in_find_and_extract() -> None:
    """Horizontal (1x5), vertical (3x1), and rectangular (2x2) merges are processed once."""
    doc = Document()

    # Horizontal 1x5 merged header
    t_horiz = doc.add_table(rows=1, cols=5)
    merged_h = t_horiz.cell(0, 0).merge(t_horiz.cell(0, 4))
    merged_h.text = "SPAN_HEADER"

    find_h = core_find_text(doc, "SPAN_HEADER")
    assert find_h["total_count"] == 1
    assert len(find_h["occurrences"]) == 1
    assert find_h["occurrences"][0]["location"] == "Table 0, Row 0, Cell 0"

    extracted_h = core_extract_document_text(doc)
    assert extracted_h["status"] == "success"
    assert extracted_h["text"].splitlines() == ["SPAN_HEADER"]

    # Vertical 3x1 + rectangular 2x2 + unmerged cells
    t_mixed = doc.add_table(rows=3, cols=3)
    t_mixed.cell(0, 0).merge(t_mixed.cell(2, 0)).text = "VERT_SPAN"
    t_mixed.cell(0, 1).merge(t_mixed.cell(1, 2)).text = "RECT_SPAN"
    t_mixed.cell(2, 1).text = "CELL_2_1"
    t_mixed.cell(2, 2).text = "CELL_2_2"

    find_v = core_find_text(doc, "VERT_SPAN")
    assert find_v["total_count"] == 1
    assert find_v["occurrences"][0]["location"] == "Table 1, Row 0, Cell 0"

    find_r = core_find_text(doc, "RECT_SPAN")
    assert find_r["total_count"] == 1
    assert find_r["occurrences"][0]["location"] == "Table 1, Row 0, Cell 1"

    extracted_all = core_extract_document_text(doc)
    assert extracted_all["text"].splitlines() == [
        "SPAN_HEADER",
        "VERT_SPAN",
        "RECT_SPAN",
        "CELL_2_1",
        "CELL_2_2",
    ]


def test_iter_unique_table_cells_nested_table_in_merged_cell() -> None:
    """Nested tables inside merged cells use independent seen sets."""
    doc = Document()
    outer = doc.add_table(rows=1, cols=3)
    outer_cell = outer.cell(0, 0).merge(outer.cell(0, 2))
    outer_cell.text = "OUTER_MERGED"

    inner = outer_cell.add_table(rows=2, cols=2)
    inner.cell(0, 0).merge(inner.cell(0, 1)).text = "INNER_MERGED"
    inner.cell(1, 0).text = "INNER_A"
    inner.cell(1, 1).text = "INNER_B"

    outer_coords = [(r, c) for r, c, _ in iter_unique_table_cells(outer)]
    assert outer_coords == [(0, 0)]

    inner_items = [(r, c, cell.text) for r, c, cell in iter_unique_table_cells(inner)]
    assert inner_items == [
        (0, 0, "INNER_MERGED"),
        (1, 0, "INNER_A"),
        (1, 1, "INNER_B"),
    ]

    assert core_find_text(doc, "OUTER_MERGED")["total_count"] == 1
    assert core_extract_document_text(doc)["text"].splitlines() == ["OUTER_MERGED"]
