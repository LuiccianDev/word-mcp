"""Document utility functions for Word Document Server.

This module provides pure utility functions for extracting text and structure,
generating atomic document copies, and normalizing .docx extensions.
"""

from __future__ import annotations

import itertools
import shutil
from collections.abc import Iterator
from typing import TYPE_CHECKING, Any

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

from word_mcp.core.document_context import atomic_write_target
from word_mcp.exception import FileOperationError


DEFAULT_DOCUMENT_TEXT_MAX_CHARS = 20_000
MAX_DOCUMENT_TEXT_CHARS = 50_000
DEFAULT_OUTLINE_MAX_PARAGRAPHS = 100
MAX_OUTLINE_PARAGRAPHS = 1000


if TYPE_CHECKING:
    from docx.table import Table, _Cell


def iter_unique_table_cells(table: Table) -> Iterator[tuple[int, int, _Cell]]:
    """Yield (row_idx, col_idx, cell) once per unique underlying <w:tc> element."""
    seen: set[Any] = set()
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            tc = cell._tc
            if tc in seen:
                continue
            seen.add(tc)
            yield r_idx, c_idx, cell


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
        text = paragraph.text
        if text.strip():
            text_parts.append(text)

    for table in doc.tables:
        for _, _, cell in iter_unique_table_cells(table):
            for paragraph in cell.paragraphs:
                text = paragraph.text
                if text.strip():
                    text_parts.append(text)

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
    style_map, default_style_name = build_paragraph_style_map(doc)

    for para_idx, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text
        if not text.strip():
            continue

        if headings_only:
            p_pr = paragraph._p.pPr
            if p_pr is None or p_pr.pStyle is None:
                continue
            style_name = resolve_paragraph_style_name(
                paragraph, style_map, default_style_name
            )
            if not style_name.startswith("Heading"):
                continue
        else:
            style_name = ""

        if safe_offset <= matched_count < slice_end:
            if not headings_only:
                style_name = resolve_paragraph_style_name(
                    paragraph, style_map, default_style_name
                )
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
        rows = table.rows
        row_count = len(rows)
        col_count = len(table.columns)
        table_data: dict[str, Any] = {
            "index": table_idx,
            "rows": row_count,
            "columns": col_count,
            "preview": [],
        }

        max_preview_rows = min(3, row_count)
        max_preview_cols = min(3, col_count)

        for row in itertools.islice(rows, max_preview_rows):
            cells = row.cells
            row_data: list[str] = []
            for col_idx in range(max_preview_cols):
                if col_idx < len(cells):
                    cell_text = cells[col_idx].text
                    preview_text = cell_text[:20] + (
                        "..." if len(cell_text) > 20 else ""
                    )
                    row_data.append(preview_text)
                else:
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
