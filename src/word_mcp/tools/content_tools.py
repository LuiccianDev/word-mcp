"""Content tools for Word Document Server.

This module provides functions to add and manipulate various types of content
in Word documents, including headings, paragraphs, tables, images, and page breaks.
"""

from __future__ import annotations

from collections.abc import Sequence
from typing import Annotated, Any

from pydantic import BaseModel, Field

from word_mcp.core import (
    core_add_bookmark,
    core_add_heading,
    core_add_hyperlink,
    core_add_page_break,
    core_add_paragraph,
    core_add_picture,
    core_add_table,
    core_add_table_of_contents,
    core_delete_paragraph,
    core_find_and_replace_text,
)
from word_mcp.core.content import core_batch_edit, validate_heading_level
from word_mcp.core.document_context import document_context
from word_mcp.exception import ValidationError
from word_mcp.models.input_models import (
    BatchEditOperationsArg,
    FilenameArg,
    HeadingLevelArg,
    ParagraphIndexArg,
    TableColsArg,
    TableDataOptionalArg,
    TableRowsArg,
)
from word_mcp.models.response_models import (
    HeadingResult,
    OperationResult,
    ParagraphResult,
    PictureResult,
    TableOfContentsResult,
    TableResult,
)
from word_mcp.validation.document_validators import (
    PathAccess,
    PathRule,
    get_active_tool_mode,
    tool_boundary,
    validate_docx_write,
)


def _normalize_operations(
    operations: Sequence[BaseModel | dict[str, Any]],
) -> list[dict[str, Any]]:
    """Convert BatchEditOperation model instances to plain dicts for core_batch_edit."""
    return [
        op.model_dump(exclude_none=True) if isinstance(op, BaseModel) else op
        for op in operations
    ]


def _validate_heading_level(level: int) -> int:
    """Validate and normalize heading level."""
    return validate_heading_level(level, param_name="heading level")


@validate_docx_write("filename")
def add_heading(
    filename: FilenameArg,
    text: Annotated[str, Field(description="Text content of the heading.")],
    level: HeadingLevelArg = 1,
) -> dict[str, Any]:
    """Add a heading to a Word document."""
    heading_level = _validate_heading_level(level)
    with document_context(filename, mode="write") as doc:
        core_add_heading(doc, text, level=heading_level)

    return HeadingResult(
        status="success",
        filename=filename,
        heading_text=text,
        heading_level=heading_level,
        message=f"Heading '{text}' (level {heading_level}) added to {filename}",
    ).model_dump()


@validate_docx_write("filename")
def add_paragraph(
    filename: FilenameArg,
    text: Annotated[str, Field(description="Text content of the paragraph.")],
    style: Annotated[
        str | None,
        Field(description="Optional Word paragraph style name (default: 'Normal')."),
    ] = None,
) -> dict[str, Any]:
    """Add a paragraph to a Word document."""
    with document_context(filename, mode="write") as doc:
        result = core_add_paragraph(doc, text, style=style)

    return ParagraphResult(
        status="success",
        filename=filename,
        paragraph_text=text,
        style_applied=result["style_applied"],
        message=f"Paragraph added to {filename}",
    ).model_dump()


@tool_boundary(
    {
        "filename": PathRule(PathAccess.DOCX_WRITE, check_ooxml=False),
        "image_path": PathRule(PathAccess.SANDBOX_FILE_READ),
    },
    operation="add picture",
)
def add_picture(
    filename: FilenameArg,
    image_path: Annotated[
        str,
        Field(
            min_length=1,
            description="Path to the image file inside WORD_MCP_DIRS.",
        ),
    ],
    width: Annotated[
        float | None,
        Field(
            gt=0.0,
            description="Optional image width in inches (must be positive).",
        ),
    ] = None,
) -> dict[str, Any]:
    """Add an image to a Word document."""
    if width is not None and width <= 0:
        raise ValidationError(f"Width must be positive, got {width}")

    with document_context(filename, mode="write") as doc:
        result = core_add_picture(doc, image_path, width=width)

    return PictureResult(
        status="success",
        filename=filename,
        image_name=result["image_name"],
        image_path=image_path,
        width_inches=width,
        message=f"Picture '{result['image_name']}' added to {filename}",
    ).model_dump()


@validate_docx_write("filename")
def add_table(
    filename: FilenameArg,
    rows: TableRowsArg,
    cols: TableColsArg,
    data: TableDataOptionalArg = None,
) -> dict[str, Any]:
    """Add a table to a Word document."""
    with document_context(filename, mode="write") as doc:
        core_add_table(doc, rows, cols, data)

    return TableResult(
        status="success",
        filename=filename,
        rows=rows,
        columns=cols,
        data_rows=len(data) if data else 0,
        message=f"Table with {rows} rows and {cols} columns added to {filename}",
    ).model_dump()


@validate_docx_write("filename")
def add_table_of_contents(
    filename: FilenameArg,
    title: Annotated[
        str,
        Field(description="Heading text displayed above the Table of Contents field."),
    ] = "Table of Contents",
    max_level: HeadingLevelArg = 3,
) -> dict[str, Any]:
    """Add a table of contents to a Word document."""
    validated_max_level = validate_heading_level(max_level, param_name="max_level")
    with document_context(filename, mode="write") as doc:
        result = core_add_table_of_contents(
            doc, title=title, max_level=validated_max_level
        )

    return TableOfContentsResult(
        status="success",
        filename=filename,
        title=title,
        entry_count=0,
        max_level=validated_max_level,
        message=result["message"],
    ).model_dump()


@validate_docx_write("filename")
def add_page_break(filename: FilenameArg) -> dict[str, Any]:
    """Add a page break to the document."""
    with document_context(filename, mode="write") as doc:
        core_add_page_break(doc)

    return OperationResult(
        status="success",
        message=f"Page break added to {filename}",
        details=None,
    ).model_dump()


@validate_docx_write("filename")
def delete_paragraph(
    filename: FilenameArg, paragraph_index: ParagraphIndexArg
) -> dict[str, Any]:
    """Delete a paragraph from a document."""
    with document_context(filename, mode="write") as doc:
        core_delete_paragraph(doc, paragraph_index)

    return OperationResult(
        status="success",
        message=f"Paragraph at index {paragraph_index} deleted successfully.",
        details=None,
    ).model_dump()


@validate_docx_write("filename")
def search_and_replace(
    filename: FilenameArg,
    find_text: Annotated[
        str,
        Field(min_length=1, description="Non-empty text substring to search for."),
    ],
    replace_text: Annotated[
        str,
        Field(description="Replacement text substituted for every match."),
    ],
) -> dict[str, Any]:
    """Search for text and replace all occurrences in a Word document."""
    if not find_text:
        raise ValidationError("Search text cannot be empty")

    with document_context(filename, mode="write") as doc:
        replacement_count = core_find_and_replace_text(doc, find_text, replace_text)
        if replacement_count == 0:
            suggestion = (
                "Verify the exact search text with find_text_in_document."
                if get_active_tool_mode() == "full"
                else "Verify the exact search text with word_document (action='find_text')."
            )
            raise ValidationError(
                f"No occurrences of '{find_text}' found in {filename}",
                suggestion=suggestion,
            )

    return OperationResult(
        status="success",
        message=(
            f"Replaced {replacement_count} occurrence(s) of '{find_text}' "
            f"with '{replace_text}' in {filename}"
        ),
        details={"replacements_made": replacement_count},
    ).model_dump()


@validate_docx_write("filename")
def add_hyperlink(
    filename: FilenameArg,
    paragraph_index: ParagraphIndexArg,
    text: Annotated[str, Field(description="Visible anchor text of the hyperlink.")],
    url: Annotated[
        str | None,
        Field(
            description="External target URL (http://, https://, or mailto:). Provide either url or bookmark."
        ),
    ] = None,
    bookmark: Annotated[
        str | None,
        Field(
            description="Internal bookmark name within the document. Provide either url or bookmark."
        ),
    ] = None,
) -> dict[str, Any]:
    """Add a hyperlink to a specific paragraph in a document."""
    with document_context(filename, mode="write") as doc:
        core_add_hyperlink(doc, paragraph_index, text, url=url, bookmark=bookmark)

    target = url if url else f"bookmark: {bookmark}"
    return {
        "status": "success",
        "message": f"Hyperlink to {target} added to paragraph {paragraph_index} in {filename}",
        "filename": filename,
    }


@validate_docx_write("filename")
def add_bookmark(
    filename: FilenameArg,
    paragraph_index: ParagraphIndexArg,
    name: Annotated[
        str,
        Field(
            min_length=1,
            description="Bookmark identifier name for internal linking.",
        ),
    ],
) -> dict[str, Any]:
    """Add a bookmark to a specific paragraph to enable internal linking."""
    with document_context(filename, mode="write") as doc:
        core_add_bookmark(doc, paragraph_index, name)

    return {
        "status": "success",
        "message": f"Bookmark '{name}' added to paragraph {paragraph_index} in {filename}",
        "filename": filename,
    }


@validate_docx_write("filename")
def batch_edit_document(
    filename: FilenameArg,
    operations: BatchEditOperationsArg,
) -> dict[str, Any]:
    """Apply multiple content edits atomically in a single document pass."""
    normalized_ops = _normalize_operations(operations)
    with document_context(filename, mode="write") as doc:
        result = core_batch_edit(doc, normalized_ops)
    return {
        "status": "success",
        "filename": filename,
        "message": f"Applied {result['applied_count']} batch edit operations to {filename}",
        **result,
    }
