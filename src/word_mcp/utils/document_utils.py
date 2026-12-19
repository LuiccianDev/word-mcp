"""Document utility functions for Word Document Server.

This module provides pure utility functions for extracting text and structure,
generating atomic document copies, and normalizing .docx extensions.
"""

from __future__ import annotations

import os
import shutil
from typing import Any

from docx import Document
from docx.document import Document as DocumentType


def core_extract_document_text(doc: DocumentType) -> dict[str, Any]:
    """Extract all non-empty paragraph and table text from an open Document."""
    text_parts: list[str] = []

    for paragraph in doc.paragraphs:
        if paragraph.text.strip():
            text_parts.append(paragraph.text)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if paragraph.text.strip():
                        text_parts.append(paragraph.text)

    return {"status": "success", "text": "\n".join(text_parts)}


def core_get_document_structure(doc: DocumentType) -> dict[str, Any]:
    """Extract paragraph and table structure previews from an open Document."""
    structure: dict[str, list[dict[str, Any]]] = {"paragraphs": [], "tables": []}

    for para_idx, paragraph in enumerate(doc.paragraphs):
        if not paragraph.text.strip():
            continue

        preview_text = paragraph.text[:100] + (
            "..." if len(paragraph.text) > 100 else ""
        )
        structure["paragraphs"].append(
            {
                "index": para_idx,
                "text": preview_text,
                "style": paragraph.style.name if paragraph.style else "Normal",
            }
        )

    for table_idx, table in enumerate(doc.tables):
        table_data: dict[str, Any] = {
            "index": table_idx,
            "rows": len(table.rows),
            "columns": len(table.columns),
            "preview": [],
        }

        max_preview_rows = min(3, len(table.rows))
        max_preview_cols = min(3, len(table.columns))

        for row_idx in range(max_preview_rows):
            row_data: list[str] = []
            for col_idx in range(max_preview_cols):
                try:
                    cell_text = table.cell(row_idx, col_idx).text
                    preview_text = cell_text[:20] + (
                        "..." if len(cell_text) > 20 else ""
                    )
                    row_data.append(preview_text)
                except IndexError:
                    row_data.append("N/A")

            if row_data:
                table_data["preview"].append(row_data)
        structure["tables"].append(table_data)

    return structure


def extract_document_text(filename: str) -> dict[str, Any]:
    """Extract all text from a Word document in a single open."""
    doc = Document(filename)
    return core_extract_document_text(doc)


def get_document_structure(filename: str) -> dict[str, Any]:
    """Get the structure of a Word document in a single open."""
    doc = Document(filename)
    return core_get_document_structure(doc)


def create_document_copy(
    source_path: str, dest_path: str | None = None
) -> tuple[bool, str, str | None]:
    """Create a copy of a document atomically via sibling temp replacement."""
    from word_mcp.core.document_context import atomic_write_target

    normalized_source = ensure_docx_extension(source_path)
    if not os.path.exists(normalized_source):
        return False, f"Source document '{normalized_source}' does not exist.", None

    if dest_path:
        normalized_dest = ensure_docx_extension(dest_path)
    else:
        base, ext = os.path.splitext(normalized_source)
        normalized_dest = f"{base}_copy{ext}"

    try:
        with atomic_write_target(normalized_dest) as tmp_path:
            shutil.copy2(normalized_source, str(tmp_path))
        return (
            True,
            f"Document successfully copied to '{normalized_dest}'.",
            normalized_dest,
        )
    except (OSError, shutil.Error) as exc:
        return False, f"Failed to copy document: {exc}", None


def normalize_extension(filename: str, default_ext: str | None) -> str:
    """Ensure a filename ends with ``default_ext`` (case-insensitive check)."""
    if not default_ext or not filename.strip() or "\x00" in filename:
        return filename
    ext = default_ext if default_ext.startswith(".") else f".{default_ext}"
    if not filename.lower().endswith(ext.lower()):
        return f"{filename}{ext}"
    return filename


def ensure_docx_extension(filename: str) -> str:
    """Ensure a filename has a .docx extension (case-insensitive check)."""
    return normalize_extension(filename, ".docx")
