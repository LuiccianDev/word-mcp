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
from docx.enum.style import WD_STYLE_TYPE
from docx.text.paragraph import Paragraph


def build_paragraph_style_map(doc: DocumentType) -> tuple[dict[str, str], str]:
    """Build a styleId-to-name map and default paragraph style name for a document."""
    style_map: dict[str, str] = {}
    default_style_name = "Normal"
    styles = doc.styles
    if styles is not None:
        for style in styles:
            if style.type != WD_STYLE_TYPE.PARAGRAPH:
                continue
            style_id = style.style_id
            style_name = style.name
            if style_id and style_name:
                style_map[style_id] = style_name
        default_style = styles.default(WD_STYLE_TYPE.PARAGRAPH)
        if default_style is not None and default_style.name:
            default_style_name = default_style.name
    return style_map, default_style_name


def resolve_paragraph_style_name(
    paragraph: Paragraph,
    style_map: dict[str, str],
    default_style_name: str = "Normal",
) -> str:
    """Resolve a paragraph's visible style name in O(1) using a prebuilt style map."""
    style_id = paragraph._p.style
    if style_id is None:
        return default_style_name
    return style_map.get(style_id, default_style_name)


def core_extract_document_text(doc: DocumentType) -> dict[str, Any]:
    """Extract all non-empty paragraph and table text from an open Document."""
    text_parts: list[str] = []

    for paragraph in doc.paragraphs:
        text = paragraph.text
        if text.strip():
            text_parts.append(text)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    text = paragraph.text
                    if text.strip():
                        text_parts.append(text)

    return {"status": "success", "text": "\n".join(text_parts)}


def core_get_document_structure(doc: DocumentType) -> dict[str, Any]:
    """Extract paragraph and table structure previews from an open Document."""
    structure: dict[str, list[dict[str, Any]]] = {"paragraphs": [], "tables": []}
    style_map, default_style_name = build_paragraph_style_map(doc)

    for para_idx, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text
        if not text.strip():
            continue

        preview_text = text[:100] + ("..." if len(text) > 100 else "")
        structure["paragraphs"].append(
            {
                "index": para_idx,
                "text": preview_text,
                "style": resolve_paragraph_style_name(
                    paragraph, style_map, default_style_name
                ),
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
