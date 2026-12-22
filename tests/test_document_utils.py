"""Unit tests for word_mcp.utils.document_utils."""

from __future__ import annotations

import os
import shutil
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest
from docx import Document

from word_mcp.utils import (
    create_document_copy,
    ensure_docx_extension,
    extract_document_text,
    get_document_structure,
)
from word_mcp.utils.document_utils import (
    core_extract_document_text,
    core_get_document_structure,
)


def _build_rich_document() -> Any:
    """Create an in-memory Document with headings, blanks, long text, and a 4x4 table."""
    doc = Document()
    doc.add_heading("Section Title", level=1)
    doc.add_paragraph("   ")
    doc.add_paragraph("Short paragraph.")
    doc.add_paragraph("A" * 120)

    table = doc.add_table(rows=4, cols=4)
    for row_idx in range(4):
        for col_idx in range(4):
            cell = table.cell(row_idx, col_idx)
            if row_idx == 0 and col_idx == 0:
                cell.text = "Header A"
                cell.add_paragraph("   ")
                cell.add_paragraph("Subheader A")
            elif row_idx == 1 and col_idx == 1:
                cell.text = "X" * 25
            else:
                cell.text = f"R{row_idx}C{col_idx}"

    return doc


def test_core_extract_document_text_handles_blanks_paragraphs_and_multiparagraph_cells() -> (
    None
):
    """Extract non-empty paragraphs and multi-paragraph table cells in order."""
    doc = _build_rich_document()

    result = core_extract_document_text(doc)

    assert result["status"] == "success"
    lines = result["text"].splitlines()
    assert lines[:3] == ["Section Title", "Short paragraph.", "A" * 120]
    assert "Header A" in lines
    assert "Subheader A" in lines
    assert "X" * 25 in lines
    assert "R3C3" in lines
    assert all(line.strip() for line in lines)


def test_extract_document_text_reads_saved_docx(tmp_path: Path) -> None:
    """Public extract_document_text wrapper matches core_extract_document_text."""
    doc = _build_rich_document()
    file_path = tmp_path / "extract_sample.docx"
    doc.save(file_path)

    result = extract_document_text(str(file_path))

    assert result == core_extract_document_text(doc)


def test_core_get_document_structure_truncates_and_previews_tables() -> None:
    """Structure omits blank paragraphs, truncates long text, and caps table preview at 3x3."""
    doc = _build_rich_document()

    structure = core_get_document_structure(doc)

    assert structure["paragraphs"] == [
        {"index": 0, "text": "Section Title", "style": "Heading 1"},
        {"index": 2, "text": "Short paragraph.", "style": "Normal"},
        {"index": 3, "text": ("A" * 100) + "...", "style": "Normal"},
    ]

    assert len(structure["tables"]) == 1
    table_info = structure["tables"][0]
    assert table_info["index"] == 0
    assert table_info["rows"] == 4
    assert table_info["columns"] == 4
    assert table_info["preview"] == [
        ["Header A\n   \nSubhead...", "R0C1", "R0C2"],
        ["R1C0", ("X" * 20) + "...", "R1C2"],
        ["R2C0", "R2C1", "R2C2"],
    ]


def test_core_get_document_structure_handles_none_style_index_error_and_empty_columns() -> (
    None
):
    """Fallback to Normal style, 'N/A' on cell IndexError, and skip empty preview rows."""

    class _FlakyTable:
        def __init__(self) -> None:
            self.rows = [
                SimpleNamespace(
                    cells=[
                        SimpleNamespace(text="cell-0-0"),
                        SimpleNamespace(text="cell-0-1"),
                    ]
                ),
                SimpleNamespace(
                    cells=[
                        SimpleNamespace(text="cell-1-0"),
                    ]
                ),
            ]
            self.columns = [object(), object()]

    class _ZeroColTable:
        def __init__(self) -> None:
            self.rows = [SimpleNamespace(cells=[])]
            self.columns: list[Any] = []

    from docx.enum.style import WD_STYLE_TYPE

    class _FakeStyles(list):
        def default(self, style_type: Any) -> Any:
            return SimpleNamespace(name="Normal")

    fake_styles = _FakeStyles(
        [SimpleNamespace(type=WD_STYLE_TYPE.PARAGRAPH, style_id="Quote", name="Quote")]
    )
    fake_doc: Any = SimpleNamespace(
        styles=fake_styles,
        paragraphs=[
            SimpleNamespace(text="", _p=SimpleNamespace(style=None)),
            SimpleNamespace(text="No style paragraph", _p=SimpleNamespace(style=None)),
            SimpleNamespace(text="B" * 100, _p=SimpleNamespace(style="Quote")),
        ],
        tables=[_FlakyTable(), _ZeroColTable()],
    )

    structure = core_get_document_structure(fake_doc)

    assert structure["paragraphs"] == [
        {"index": 1, "text": "No style paragraph", "style": "Normal"},
        {"index": 2, "text": "B" * 100, "style": "Quote"},
    ]
    assert structure["tables"] == [
        {
            "index": 0,
            "rows": 2,
            "columns": 2,
            "preview": [
                ["cell-0-0", "cell-0-1"],
                ["cell-1-0", "N/A"],
            ],
        },
        {
            "index": 1,
            "rows": 1,
            "columns": 0,
            "preview": [],
        },
    ]


def test_get_document_structure_reads_saved_docx(tmp_path: Path) -> None:
    """Public get_document_structure wrapper matches core_get_document_structure."""
    doc = _build_rich_document()
    file_path = tmp_path / "structure_sample.docx"
    doc.save(file_path)

    structure = get_document_structure(str(file_path))

    assert structure == core_get_document_structure(doc)


@pytest.mark.parametrize(
    ("raw_name", "expected"),
    [
        ("report", "report.docx"),
        ("nested/path/report", "nested/path/report.docx"),
        ("report.docx", "report.docx"),
        ("REPORT.DOCX", "REPORT.DOCX"),
        ("mixed.DocX", "mixed.DocX"),
    ],
)
def test_ensure_docx_extension(raw_name: str, expected: str) -> None:
    """Normalize missing .docx suffix while preserving existing case-insensitive suffix."""
    assert ensure_docx_extension(raw_name) == expected


def test_create_document_copy_missing_source(tmp_path: Path) -> None:
    """Return failure tuple when source file does not exist."""
    missing_source = tmp_path / "missing.docx"

    ok, message, dest = create_document_copy(str(missing_source))

    assert ok is False
    assert "does not exist" in message
    assert dest is None


def test_create_document_copy_default_destination(tmp_path: Path) -> None:
    """Create <base>_copy<ext> when destination path is omitted."""
    source = tmp_path / "sample.docx"
    doc = Document()
    doc.add_paragraph("Original content")
    doc.save(source)

    ok, message, dest = create_document_copy(str(source))

    expected_dest = tmp_path / "sample_copy.docx"
    assert ok is True
    assert dest == str(expected_dest)
    assert str(expected_dest) in message
    assert expected_dest.exists()
    assert extract_document_text(str(expected_dest))["text"] == "Original content"


def test_create_document_copy_explicit_destination(tmp_path: Path) -> None:
    """Copy document accurately to an explicit destination path."""
    source = tmp_path / "source.docx"
    dest_path = tmp_path / "explicit_copy.docx"
    doc = Document()
    doc.add_paragraph("Copied body")
    doc.save(source)

    ok, message, dest = create_document_copy(str(source), str(dest_path))

    assert ok is True
    assert dest == str(dest_path)
    assert str(dest_path) in message
    assert dest_path.exists()
    assert extract_document_text(str(dest_path))["text"] == "Copied body"


def test_create_document_copy_missing_parent_directory(tmp_path: Path) -> None:
    """Create missing destination parent directory atomically when copying."""
    source = tmp_path / "source.docx"
    Document().save(source)
    missing_parent_dest = tmp_path / "nonexistent_dir" / "copy.docx"

    ok, message, dest = create_document_copy(str(source), str(missing_parent_dest))

    assert ok is True
    assert "successfully copied" in message
    assert dest == str(missing_parent_dest.resolve())
    assert missing_parent_dest.is_file()


@pytest.mark.parametrize(
    "error_factory",
    [
        lambda: OSError("disk full"),
        lambda: shutil.Error("copy failed"),
    ],
)
def test_create_document_copy_cleans_temp_file_on_copy_error(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    error_factory: Any,
) -> None:
    """Clean up staged temporary files when shutil.copy2 raises OSError or shutil.Error."""
    source = tmp_path / "source.docx"
    dest_path = tmp_path / "target.docx"
    Document().save(source)

    def _failing_copy2(src: str, dst: str) -> None:
        raise error_factory()

    monkeypatch.setattr(shutil, "copy2", _failing_copy2)

    ok, message, dest = create_document_copy(str(source), str(dest_path))

    assert ok is False
    assert message in ("disk full", "copy failed")
    assert dest is None
    assert not dest_path.exists()
    assert [p.name for p in tmp_path.iterdir()] == ["source.docx"]


def test_create_document_copy_handles_file_operation_error_and_cleans_temp(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Catch FileOperationError from atomic_write_target and leave no orphaned temp files."""
    source = tmp_path / "source.docx"
    dest_path = tmp_path / "locked.docx"
    Document().save(source)

    def _failing_replace(src: Any, dst: Any) -> None:
        raise PermissionError("file locked")

    monkeypatch.setattr(os, "replace", _failing_replace)

    ok, message, dest = create_document_copy(str(source), str(dest_path))

    assert ok is False
    assert "file locked" in message
    assert dest is None
    assert not dest_path.exists()
    assert [p.name for p in tmp_path.iterdir()] == ["source.docx"]
