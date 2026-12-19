"""Document utility functions for Word Document Server.

This module provides pure utility functions for extracting text and structure,
generating atomic document copies, and normalizing .docx extensions.
"""

from __future__ import annotations

import contextlib
import os
import shutil
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.document import Document as DocumentType


DEFAULT_DOCUMENT_TEXT_MAX_CHARS = 20_000
MAX_DOCUMENT_TEXT_CHARS = 50_000
DEFAULT_OUTLINE_MAX_PARAGRAPHS = 100
MAX_OUTLINE_PARAGRAPHS = 1000


def core_extract_document_text(
    doc: DocumentType,
    max_chars: int = DEFAULT_DOCUMENT_TEXT_MAX_CHARS,
    offset: int = 0,
) -> dict[str, Any]:
    """Extract non-empty paragraph and table text from an open Document with pagination."""
    safe_offset = max(0, int(offset))
    char_limit = min(max(1, int(max_chars)), MAX_DOCUMENT_TEXT_CHARS)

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

    full_text = "\n".join(text_parts)
    total_chars = len(full_text)
    sliced_text = full_text[safe_offset : safe_offset + char_limit]
    returned_chars = len(sliced_text)
    truncated = (safe_offset + returned_chars) < total_chars
    next_offset = safe_offset + returned_chars if truncated else None

    return {
        "status": "success",
        "text": sliced_text,
        "total_chars": total_chars,
        "returned_chars": returned_chars,
        "truncated": truncated,
        "next_offset": next_offset,
    }


def core_get_document_structure(
    doc: DocumentType,
    max_paragraphs: int = DEFAULT_OUTLINE_MAX_PARAGRAPHS,
    offset: int = 0,
    headings_only: bool = False,
) -> dict[str, Any]:
    """Extract paginated paragraph and table structure previews from an open Document."""
    safe_offset = max(0, int(offset))
    para_limit = min(max(1, int(max_paragraphs)), MAX_OUTLINE_PARAGRAPHS)

    paragraphs: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    matched_count = 0
    slice_end = safe_offset + para_limit

    for para_idx, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text
        if not text.strip():
            continue

        if headings_only:
            p_pr = paragraph._p.pPr
            if p_pr is None or p_pr.pStyle is None:
                continue
            style_name = paragraph.style.name if paragraph.style else "Normal"
            if not style_name.startswith("Heading"):
                continue
        else:
            style_name = ""

        if safe_offset <= matched_count < slice_end:
            if not headings_only:
                style_name = paragraph.style.name if paragraph.style else "Normal"
            preview_text = text[:100] + ("..." if len(text) > 100 else "")
            paragraphs.append(
                {
                    "index": para_idx,
                    "text": preview_text,
                    "style": style_name,
                }
            )
        matched_count += 1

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
        tables.append(table_data)

    returned_paragraphs = len(paragraphs)
    truncated = (safe_offset + returned_paragraphs) < matched_count
    next_offset = safe_offset + returned_paragraphs if truncated else None

    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "total_paragraphs": matched_count,
        "returned_paragraphs": returned_paragraphs,
        "truncated": truncated,
        "next_offset": next_offset,
    }


def extract_document_text(
    filename: str,
    max_chars: int = DEFAULT_DOCUMENT_TEXT_MAX_CHARS,
    offset: int = 0,
) -> dict[str, Any]:
    """Extract text from a Word document in a single open with optional pagination."""
    doc = Document(filename)
    return core_extract_document_text(doc, max_chars=max_chars, offset=offset)


def get_document_structure(
    filename: str,
    max_paragraphs: int = DEFAULT_OUTLINE_MAX_PARAGRAPHS,
    offset: int = 0,
    headings_only: bool = False,
) -> dict[str, Any]:
    """Get the structure of a Word document in a single open with optional pagination."""
    doc = Document(filename)
    return core_get_document_structure(
        doc,
        max_paragraphs=max_paragraphs,
        offset=offset,
        headings_only=headings_only,
    )


def create_document_copy(
    source_path: str, dest_path: str | None = None
) -> tuple[bool, str, str | None]:
    """Create a copy of a document atomically via sibling temp replacement."""
    if not os.path.exists(source_path):
        return False, f"Source document '{source_path}' does not exist.", None

    if not dest_path:
        base, ext = os.path.splitext(source_path)
        dest_path = f"{base}_copy{ext}"

    target = Path(dest_path)
    if not target.parent.exists():
        return False, f"Parent directory '{target.parent}' does not exist.", None

    fd, tmp_name = tempfile.mkstemp(
        dir=str(target.parent),
        prefix=f".{target.stem}.",
        suffix=target.suffix or ".tmp",
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(source_path, str(tmp_path))
        os.replace(tmp_path, target)
        return True, f"Document successfully copied to '{dest_path}'.", dest_path
    except (OSError, shutil.Error) as exc:
        with contextlib.suppress(OSError):
            tmp_path.unlink(missing_ok=True)
        return False, f"Failed to copy document: {exc}", None


def ensure_docx_extension(filename: str) -> str:
    """Ensure a filename has a .docx extension (case-insensitive check)."""
    if not filename.lower().endswith(".docx"):
        return filename + ".docx"
    return filename
