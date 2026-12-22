"""Formatting tools for Word Document Server.

These tools handle formatting operations for Word documents,
including text formatting, table formatting, and custom styles.
"""

from __future__ import annotations

from typing import Any

from docx.enum.style import WD_STYLE_TYPE

from word_mcp.core import (
    apply_table_style,
    core_format_text,
    core_set_page_layout,
    core_set_section_footer,
    core_set_section_header,
    create_style,
)
from word_mcp.core.document_context import document_context
from word_mcp.core.formatting import _resolve_color
from word_mcp.core.tables import validate_border_style, validate_table_shading
from word_mcp.exception import DocumentProcessingError
from word_mcp.models.response_models import (
    StyleResult,
    TableFormatResult,
    TextFormatResult,
)
from word_mcp.validation.document_validators import validate_docx_write


@validate_docx_write("filename")
async def format_text(
    filename: str,
    paragraph_index: int,
    start_pos: int,
    end_pos: int,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    color: str | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
) -> dict[str, Any]:
    """Format a specific range of text within a paragraph."""
    p_index = int(paragraph_index)
    s_pos = int(start_pos)
    e_pos = int(end_pos)
    f_size = int(font_size) if font_size is not None else None
    if color is not None:
        _resolve_color(color)

    with document_context(filename, mode="write") as doc:
        result = core_format_text(
            doc,
            p_index,
            s_pos,
            e_pos,
            bold=bold,
            italic=italic,
            underline=underline,
            color=color,
            font_size=f_size,
            font_name=font_name,
        )

    return TextFormatResult(
        status="success",
        filename=filename,
        paragraph_index=p_index,
        text_formatted=result["text_formatted"],
        formatting_applied=result["formatting_applied"],
        message=f"Text formatted successfully in paragraph {p_index}.",
    ).model_dump()


@validate_docx_write("filename")
async def create_custom_style(
    filename: str,
    style_name: str,
    bold: bool | None = None,
    italic: bool | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
    color: str | None = None,
    base_style: str | None = None,
) -> dict[str, Any]:
    """Create a custom style in the document."""
    font_properties: dict[str, Any] = {}
    if bold is not None:
        font_properties["bold"] = bold
    if italic is not None:
        font_properties["italic"] = italic
    if font_size is not None:
        font_properties["size"] = font_size
    if font_name is not None:
        font_properties["name"] = font_name
    if color is not None:
        font_properties["color"] = color

    with document_context(filename, mode="write") as doc:
        create_style(
            doc,
            style_name,
            WD_STYLE_TYPE.PARAGRAPH,
            base_style=base_style,
            font_props=font_properties,
        )

    return StyleResult(
        status="success",
        filename=filename,
        style_name=style_name,
        style_type="PARAGRAPH",
        font_properties=font_properties,
        message=f"Style '{style_name}' created successfully.",
    ).model_dump()


@validate_docx_write("filename")
async def format_table(
    filename: str,
    table_index: int,
    has_header_row: bool | None = None,
    border_style: str | None = None,
    shading: list[list[str]] | None = None,
) -> dict[str, Any]:
    """Format a table with borders, shading, and structure."""
    t_index = int(table_index)
    normalized_border: str | None = None
    if border_style is not None:
        normalized_border = validate_border_style(border_style)

    table_shading: list[list[str | None]] | None = None
    if shading is not None:
        table_shading = [list(row) for row in shading]
        validate_table_shading(table_shading)

    shading_applied = False
    with document_context(filename, mode="write") as doc:
        if t_index < 0 or t_index >= len(doc.tables):
            raise IndexError(
                f"Invalid table index {t_index}. Document has {len(doc.tables)} tables."
            )

        table = doc.tables[t_index]
        try:
            success = apply_table_style(
                table, has_header_row or False, normalized_border, table_shading
            )
        except (OSError, ValueError, KeyError) as exc:
            detail = str(exc).strip() or type(exc).__name__
            raise DocumentProcessingError(
                f"Failed to apply table style to table at index {t_index}: {detail}"
            ) from exc
        if not success:
            raise DocumentProcessingError(
                f"Failed to apply table style to table at index {t_index}"
            )
        if table_shading is not None:
            shading_applied = any(
                bool(color)
                for row_idx, row_colors in enumerate(table_shading)
                if row_idx < len(table.rows)
                for col_idx, color in enumerate(row_colors)
                if col_idx < len(table.rows[row_idx].cells)
            )

    return TableFormatResult(
        status="success",
        filename=filename,
        table_index=t_index,
        header_row_applied=has_header_row or False,
        border_style=normalized_border,
        shading_applied=shading_applied,
        message=f"Table at index {t_index} formatted successfully.",
    ).model_dump()


@validate_docx_write("filename")
async def add_header(
    filename: str, text: str, section_index: int = 0
) -> dict[str, Any]:
    """Add or update the primary header of a specific section in the document."""
    with document_context(filename, mode="write") as doc:
        core_set_section_header(doc, text, section_idx=section_index)

    return {
        "status": "success",
        "message": f"Header successfully updated in section {section_index} of {filename}",
        "filename": filename,
    }


@validate_docx_write("filename")
async def add_footer(
    filename: str, text: str, section_index: int = 0
) -> dict[str, Any]:
    """Add or update the primary footer of a specific section in the document."""
    with document_context(filename, mode="write") as doc:
        core_set_section_footer(doc, text, section_idx=section_index)

    return {
        "status": "success",
        "message": f"Footer successfully updated in section {section_index} of {filename}",
        "filename": filename,
    }


@validate_docx_write("filename")
async def set_page_layout(
    filename: str,
    section_index: int = 0,
    orientation: str = "portrait",
    page_size: str = "letter",
) -> dict[str, Any]:
    """Set the page layout orientation and page size for a specific section."""
    with document_context(filename, mode="write") as doc:
        core_set_page_layout(
            doc,
            section_idx=section_index,
            orientation=orientation,
            page_size=page_size,
        )

    return {
        "status": "success",
        "message": f"Successfully set section {section_index} layout to {orientation} ({page_size})",
        "filename": filename,
    }
