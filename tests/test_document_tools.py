"""Tests for the document_tools module."""

import os
from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document

# Assuming document_tools.py is in src/word_mcp/tools
from word_mcp.core.document import core_copy_document
from word_mcp.tools import document_tools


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
    assert result == {
        "status": "success",
        "text": "This is a test document.",
        "returned_chars": 24,
        "total_chars": 24,
        "truncated": False,
        "next_offset": None,
    }


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_outline(temp_docx_file: str) -> None:
    """Test getting document outline."""
    result = await document_tools.get_document_outline(temp_docx_file)
    assert result == {
        "paragraphs": [
            {"index": 0, "text": "This is a test document.", "style": "Normal"}
        ],
        "tables": [],
        "returned_paragraphs": 1,
        "total_paragraphs": 1,
        "truncated": False,
        "next_offset": None,
    }


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_text_and_outline_with_headings_blanks_and_large_table(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify exact text extraction and outline previews for headings, blanks, long text, and >3x3 tables."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "rich_document.docx"
    doc = Document()
    doc.add_heading("Project Overview", level=1)
    doc.add_paragraph("   ")
    long_paragraph = "L" * 115
    doc.add_paragraph(long_paragraph)

    table = doc.add_table(rows=4, cols=4)
    for row_idx in range(4):
        for col_idx in range(4):
            cell = table.cell(row_idx, col_idx)
            if row_idx == 0 and col_idx == 0:
                cell.text = "Column Title"
                cell.add_paragraph("Extra line")
            elif row_idx == 2 and col_idx == 2:
                cell.text = "Z" * 24
            else:
                cell.text = f"T{row_idx}{col_idx}"
    doc.save(doc_path)

    text_result = await document_tools.get_document_text(str(doc_path))
    assert text_result["status"] == "success"
    assert text_result["text"] == "\n".join(
        [
            "Project Overview",
            long_paragraph,
            "Column Title",
            "Extra line",
            "T01",
            "T02",
            "T03",
            "T10",
            "T11",
            "T12",
            "T13",
            "T20",
            "T21",
            "Z" * 24,
            "T23",
            "T30",
            "T31",
            "T32",
            "T33",
        ]
    )

    outline_result = await document_tools.get_document_outline(str(doc_path))
    assert outline_result == {
        "paragraphs": [
            {"index": 0, "text": "Project Overview", "style": "Heading 1"},
            {"index": 2, "text": ("L" * 100) + "...", "style": "Normal"},
        ],
        "tables": [
            {
                "index": 0,
                "rows": 4,
                "columns": 4,
                "preview": [
                    ["Column Title\nExtra l...", "T01", "T02"],
                    ["T10", "T11", "T12"],
                    ["T20", "T21", ("Z" * 20) + "..."],
                ],
            }
        ],
        "returned_paragraphs": 2,
        "total_paragraphs": 2,
        "truncated": False,
        "next_offset": None,
    }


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
async def test_copy_document_default_destination_and_empty_string(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test copying with omitted destination derives *_copy.docx, while '' fails validation."""
    empty_res = await document_tools.copy_document(temp_docx_file, "")
    assert empty_res["status"] == "error"
    assert empty_res["error_type"] == "validation"
    expected_copy = tmp_path / "test_document_copy.docx"
    assert not expected_copy.exists()

    result = await document_tools.copy_document(temp_docx_file)
    assert result["status"] == "success"
    assert Path(result["destination_path"]).resolve() == expected_copy.resolve()
    assert expected_copy.is_file()
    copied_doc = Document(expected_copy)
    assert [p.text for p in copied_doc.paragraphs] == ["This is a test document."]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_copy_document_default_dest_and_extension_normalization(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test copy_document with omitted destination, missing .docx suffix, and missing source."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    source_path = tmp_path / "report.docx"
    doc = Document()
    doc.add_paragraph("Copy source text.")
    doc.save(source_path)

    default_copy = await document_tools.copy_document(str(source_path))
    expected_default = tmp_path / "report_copy.docx"
    assert default_copy["status"] == "success"
    assert default_copy["destination_path"] == str(expected_default)
    assert expected_default.exists()

    no_ext_dest = tmp_path / "normalized_dest"
    normalized_copy = await document_tools.copy_document(
        str(source_path), str(no_ext_dest)
    )
    expected_normalized = tmp_path / "normalized_dest.docx"
    assert normalized_copy["status"] == "success"
    assert normalized_copy["destination_path"] == str(expected_normalized)
    assert expected_normalized.exists()

    missing_res = await document_tools.copy_document(str(tmp_path / "missing.docx"))
    assert missing_res["status"] == "error"


def test_core_copy_document_missing_source_default_dest_and_no_extension(
    tmp_path: Path,
) -> None:
    """Test core_copy_document directly for FileNotFoundError, default _copy suffix, and extension normalization."""
    with pytest.raises(FileNotFoundError, match="does not exist"):
        core_copy_document(str(tmp_path / "nonexistent"))

    source_path = tmp_path / "draft.docx"
    doc = Document()
    doc.add_paragraph("Draft body.")
    doc.save(source_path)

    default_dest = core_copy_document(str(tmp_path / "draft"))
    assert default_dest == str(tmp_path / "draft_copy.docx")
    assert Path(default_dest).exists()

    explicit_dest = core_copy_document(
        str(tmp_path / "draft"), str(tmp_path / "archive_copy")
    )
    assert explicit_dest == str(tmp_path / "archive_copy.docx")
    assert Path(explicit_dest).exists()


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


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_outline_default_limit_and_pagination(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test get_document_outline defaults to 100 paragraphs and paginates cleanly."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "outline_2000.docx"
    doc = Document()
    for i in range(2000):
        doc.add_paragraph(f"Paragraph {i}")
    doc.save(doc_path)

    first_page = await document_tools.get_document_outline(str(doc_path))
    assert len(first_page["paragraphs"]) == 100
    assert first_page["total_paragraphs"] == 2000
    assert first_page["returned_paragraphs"] == 100
    assert first_page["truncated"] is True
    assert first_page["next_offset"] == 100
    assert first_page["paragraphs"][0]["index"] == 0
    assert first_page["paragraphs"][-1]["index"] == 99

    second_page = await document_tools.get_document_outline(
        str(doc_path), max_paragraphs=100, offset=first_page["next_offset"]
    )
    assert len(second_page["paragraphs"]) == 100
    assert second_page["paragraphs"][0]["index"] == 100
    assert second_page["next_offset"] == 200
    assert second_page["truncated"] is True

    last_page = await document_tools.get_document_outline(
        str(doc_path), max_paragraphs=100, offset=1950
    )
    assert len(last_page["paragraphs"]) == 50
    assert last_page["returned_paragraphs"] == 50
    assert last_page["truncated"] is False
    assert last_page["next_offset"] is None

    # Input normalization: negative offset and max_paragraphs < 1
    normalized = await document_tools.get_document_outline(
        str(doc_path), max_paragraphs=0, offset=-10
    )
    assert normalized["returned_paragraphs"] == 1
    assert normalized["paragraphs"][0]["index"] == 0
    assert normalized["truncated"] is True
    assert normalized["next_offset"] == 1


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_outline_headings_only_retains_tables(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test headings_only=True returns only heading paragraphs while keeping tables."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "headings_and_tables.docx"
    doc = Document()
    doc.add_heading("Section One", level=1)
    doc.add_paragraph("Body paragraph one.")
    doc.add_heading("Subsection 1.1", level=2)
    doc.add_paragraph("Body paragraph two.")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Col A"
    table.cell(0, 1).text = "Col B"
    doc.save(doc_path)

    res = await document_tools.get_document_outline(str(doc_path), headings_only=True)
    assert [p["text"] for p in res["paragraphs"]] == ["Section One", "Subsection 1.1"]
    assert all(p["style"].startswith("Heading") for p in res["paragraphs"])
    assert res["total_paragraphs"] == 2
    assert res["returned_paragraphs"] == 2
    assert res["truncated"] is False
    assert res["next_offset"] is None
    assert len(res["tables"]) == 1
    assert res["tables"][0]["rows"] == 2


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_document_text_truncation_and_lossless_pagination(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test get_document_text truncates at max_chars and reassembles without loss."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "long_text.docx"
    doc = Document()
    expected_lines = [f"Line {i:03d}: " + ("a" * 40) for i in range(20)]
    for line in expected_lines:
        doc.add_paragraph(line)
    doc.save(doc_path)
    expected_full_text = "\n".join(expected_lines)

    chunks: list[str] = []
    offset = 0
    while True:
        res = await document_tools.get_document_text(
            str(doc_path), max_chars=250, offset=offset
        )
        assert res["status"] == "success"
        assert res["total_chars"] == len(expected_full_text)
        assert res["returned_chars"] == len(res["text"])
        chunks.append(res["text"])
        if not res["truncated"]:
            assert res["next_offset"] is None
            break
        assert res["next_offset"] == offset + res["returned_chars"]
        offset = res["next_offset"]

    assert "".join(chunks) == expected_full_text

    # Negative offset and max_chars < 1 normalize cleanly
    edge = await document_tools.get_document_text(str(doc_path), max_chars=0, offset=-5)
    assert edge["returned_chars"] == 1
    assert edge["text"] == expected_full_text[0]
    assert edge["truncated"] is True
    assert edge["next_offset"] == 1

    # Past-end offset returns empty slice without truncation
    past_end = await document_tools.get_document_text(
        str(doc_path), max_chars=100, offset=len(expected_full_text) + 10
    )
    assert past_end["text"] == ""
    assert past_end["returned_chars"] == 0
    assert past_end["truncated"] is False
    assert past_end["next_offset"] is None


@pytest.mark.asyncio  # type: ignore[misc]
async def test_list_available_documents_lazy_resolution_on_500_files(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test list_available_documents only resolves and stats files needed for the page."""
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    for i in range(500):
        (tmp_path / f"doc_{i:04d}.docx").write_bytes(b"placeholder")
    # Temporary file and symlink must be skipped before resolution
    (tmp_path / "~$temp.docx").write_bytes(b"temp")
    symlink_target = tmp_path / "doc_0000.docx"
    try:
        (tmp_path / "aaa_symlink.docx").symlink_to(symlink_target)
    except OSError:
        # Windows without Developer Mode/admin cannot create symlinks; temp file still verifies skip.
        pass

    original_resolve = document_tools.resolve_sandboxed_path
    resolve_calls: list[str] = []

    def spy_resolve(path: str, **kwargs: object) -> Path:
        resolve_calls.append(path)
        return original_resolve(path, **kwargs)

    monkeypatch.setattr(document_tools, "resolve_sandboxed_path", spy_resolve)

    result = await document_tools.list_available_documents(
        directory=str(tmp_path), page=1, page_size=20
    )
    assert result["status"] == "success"
    assert len(result["documents"]) == 20
    assert result["pagination"] == {
        "page": 1,
        "page_size": 20,
        "total": 500,
        "has_more": True,
    }
    assert result["documents"][0]["name"] == "doc_0000.docx"
    assert result["documents"][-1]["name"] == "doc_0019.docx"
    docx_resolve_calls = [p for p in resolve_calls if p.lower().endswith(".docx")]
    assert len(docx_resolve_calls) == 20
    assert all(
        "aaa_symlink.docx" not in p and "~$temp.docx" not in p
        for p in docx_resolve_calls
    )


from word_mcp.core.document import core_find_text
from word_mcp.utils.document_utils import (
    core_extract_document_text,
    iter_unique_table_cells,
)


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
