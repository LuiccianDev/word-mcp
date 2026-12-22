"""Formatting tools for Word Document Server.

These tools handle formatting operations for Word documents,
including text formatting, table formatting, and custom styles.
"""

from __future__ import annotations

from typing import Annotated, Any

from docx.enum.style import WD_STYLE_TYPE
from pydantic import Field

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
from word_mcp.models.input_models import (
    BorderStyleOptionalArg,
    FilenameArg,
    FontNameOptionalArg,
    FontSizeIntOptionalArg,
    OrientationArg,
    PageSizeArg,
    ParagraphIndexArg,
    SectionIndexArg,
    TableIndexArg,
)
from word_mcp.models.response_models import (
    StyleResult,
    TableFormatResult,
    TextFormatResult,
)
from word_mcp.validation.document_validators import validate_docx_write


@validate_docx_write("filename")
def format_text(
    filename: FilenameArg,
    paragraph_index: ParagraphIndexArg,
    start_pos: Annotated[
        int,
        Field(
            ge=0,
            description="0-based inclusive starting character offset within the paragraph.",
        ),
    ],
    end_pos: Annotated[
        int,
        Field(
            ge=1,
            description="0-based exclusive ending character offset (must exceed start_pos).",
        ),
    ],
    bold: Annotated[
        bool | None,
        Field(description="Optional bold flag applied to the target text range."),
    ] = None,
    italic: Annotated[
        bool | None,
        Field(description="Optional italic flag applied to the target text range."),
    ] = None,
    underline: Annotated[
        bool | None,
        Field(description="Optional underline flag applied to the target text range."),
    ] = None,
    color: Annotated[
        str | None,
        Field(
            description="Optional named color (for example, 'red', 'blue') or 6-digit hex RGB color (for example, '#1F4E79')."
        ),
    ] = None,
    font_size: FontSizeIntOptionalArg = None,
    font_name: FontNameOptionalArg = None,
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
def create_custom_style(
    filename: FilenameArg,
    style_name: Annotated[
        str,
        Field(min_length=1, description="Unique name for the new paragraph style."),
    ],
    bold: Annotated[
        bool | None, Field(description="Optional bold setting for the style.")
    ] = None,
    italic: Annotated[
        bool | None, Field(description="Optional italic setting for the style.")
    ] = None,
    font_size: FontSizeIntOptionalArg = None,
    font_name: FontNameOptionalArg = None,
    color: Annotated[
        str | None,
        Field(description="Optional named color or 6-digit hex RGB color."),
    ] = None,
    base_style: Annotated[
        str | None,
        Field(description="Optional existing base style name to inherit from."),
    ] = None,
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
def format_table(
    filename: FilenameArg,
    table_index: TableIndexArg,
    has_header_row: Annotated[
        bool | None,
        Field(description="When true, formats the first row as a bold header row."),
    ] = None,
    border_style: BorderStyleOptionalArg = None,
    shading: Annotated[
        list[list[str]] | None,
        Field(
            description="Optional 2D list of 6-digit hex RGB background colors (for example, 'F0F6FC') by row and column."
        ),
    ] = None,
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
def add_header(
    filename: FilenameArg,
    text: Annotated[str, Field(description="Text content for the section header.")],
    section_index: SectionIndexArg = 0,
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
def add_footer(
    filename: FilenameArg,
    text: Annotated[str, Field(description="Text content for the section footer.")],
    section_index: SectionIndexArg = 0,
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
def set_page_layout(
    filename: FilenameArg,
    section_index: SectionIndexArg = 0,
    orientation: OrientationArg = "portrait",
    page_size: PageSizeArg = "letter",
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
