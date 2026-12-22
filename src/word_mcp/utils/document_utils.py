"""Document utility functions for Word Document Server.

This module provides pure utility functions for extracting text and structure,
generating atomic document copies, and normalizing .docx extensions.
"""

from __future__ import annotations

import shutil
from typing import Any

from docx import Document
from docx.document import Document as DocumentType

from word_mcp.core.document_context import atomic_write_target
from word_mcp.exception import FileOperationError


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
    from word_mcp.exception import SecurityError, ValidationError
    from word_mcp.validation.document_validators import PathAccess, validate_path

    try:
        resolved_source = validate_path(
            source_path,
            PathAccess.SANDBOX_FILE_READ,
            param_name="source_path",
        )
        if dest_path is None:
            raw_dest = str(
                resolved_source.with_name(
                    f"{resolved_source.stem}_copy{resolved_source.suffix}"
                )
            )
        else:
            raw_dest = dest_path

        resolved_dest = validate_path(
            raw_dest,
            PathAccess.SANDBOX_FILE_WRITE,
            param_name="dest_path",
        )
        with atomic_write_target(resolved_dest) as tmp_path:
            shutil.copy2(str(resolved_source), str(tmp_path))
        dest_str = str(resolved_dest)
        return True, f"Document successfully copied to '{dest_str}'.", dest_str
    except (ValidationError, SecurityError, FileOperationError, OSError, shutil.Error) as exc:
        return False, str(exc), None


def ensure_docx_extension(filename: str) -> str:
    """Ensure a filename has a .docx extension (case-insensitive check)."""
    if not filename.lower().endswith(".docx"):
        return filename + ".docx"
    return filename
