"""Batch and composite document building tools for Word MCP Server.

This module provides high-efficiency tools to build full documents or insert
multiple content blocks (headings, paragraphs, tables, lists, breaks) in a single pass.
"""

from __future__ import annotations

from collections.abc import Sequence
from typing import Any

from pydantic import BaseModel

from word_mcp.core.batch import (
    core_build_document,
    core_create_from_markdown,
    render_elements_batch,
    validate_batch_elements,
)
from word_mcp.core.document_context import document_context
from word_mcp.exception import ValidationError
from word_mcp.models.input_models import (
    ElementsOptionalArg,
    ElementsRequiredArg,
    FilenameArg,
    FontNameOptionalArg,
    FontSizeFloatOptionalArg,
    FooterTextOptionalArg,
    HeaderTextOptionalArg,
    LineSpacingOptionalArg,
    MarginsOptionalArg,
    MarkdownContentArg,
    OptionalAuthorArg,
    OptionalTitleArg,
    OrientationOptionalArg,
    PageNumbersArg,
    PageSizeOptionalArg,
    PresetArg,
    SpaceAfterOptionalArg,
)
from word_mcp.models.response_models import BuildDocumentResult
from word_mcp.validation.document_validators import (
    PathAccess,
    PathRule,
    tool_boundary,
)


def _require_filename(filename: str | None) -> str:
    """Ensure a target filename was resolved before document operations."""
    if filename is None:
        raise ValidationError(
            "Parameter 'filename' is required.",
            suggestion="Provide a valid file path string for 'filename' or 'file_path'.",
            details={"param": "filename"},
        )
    return filename


def _normalize_margins(
    margins: BaseModel | dict[str, float] | None,
) -> dict[str, float] | None:
    """Convert PageMargins model instance to a plain dict for core/batch."""
    if margins is None:
        return None
    if isinstance(margins, BaseModel):
        return margins.model_dump(exclude_none=True)
    return margins


def _normalize_elements(
    elements: Sequence[BaseModel | dict[str, Any]] | None,
) -> list[dict[str, Any]] | None:
    """Convert DocumentElement model instances to plain dicts for core/batch."""
    if elements is None:
        return None
    return [
        elem.model_dump(exclude_none=True) if isinstance(elem, BaseModel) else elem
        for elem in elements
    ]


@tool_boundary(
    {
        "filename": PathRule(
            PathAccess.DOCX_CREATE, aliases=("file_path",), default_ext=".docx"
        )
    },
    operation="build document",
)
def build_document(
    filename: FilenameArg,
    title: OptionalTitleArg = None,
    author: OptionalAuthorArg = None,
    preset: PresetArg = None,
    font_name: FontNameOptionalArg = None,
    font_size: FontSizeFloatOptionalArg = None,
    line_spacing: LineSpacingOptionalArg = None,
    space_after: SpaceAfterOptionalArg = None,
    margins: MarginsOptionalArg = None,
    orientation: OrientationOptionalArg = None,
    header_text: HeaderTextOptionalArg = None,
    footer_text: FooterTextOptionalArg = None,
    page_numbers: PageNumbersArg = False,
    elements: ElementsOptionalArg = None,
    page_size: PageSizeOptionalArg = None,
) -> dict[str, Any]:
    """Build a complete Word document with typography, margins, header/footer and content in a single pass."""
    normalized_elements = _normalize_elements(elements)
    normalized_margins = _normalize_margins(margins)
    validate_batch_elements(normalized_elements)
    target = _require_filename(filename)
    with document_context(target, mode="create") as doc:
        res = core_build_document(
            doc=doc,
            title=title,
            author=author,
            preset=preset,
            font_name=font_name,
            font_size=font_size,
            line_spacing=line_spacing,
            space_after=space_after,
            margins=normalized_margins,
            orientation=orientation,
            header_text=header_text,
            footer_text=footer_text,
            page_numbers=page_numbers,
            elements=normalized_elements,
            page_size=page_size,
        )

    return BuildDocumentResult(
        status="success",
        filename=target,
        total_elements=res["total_elements"],
        element_counts=res["element_counts"],
        summary=res["summary"],
        message=f"Document '{target}' successfully built in a single pass ({res['summary']}).",
    ).model_dump()


@tool_boundary(
    {
        "filename": PathRule(
            PathAccess.DOCX_CREATE, aliases=("file_path",), default_ext=".docx"
        )
    },
    operation="create from markdown",
)
def create_from_markdown(
    markdown_content: MarkdownContentArg,
    filename: FilenameArg,
    title: OptionalTitleArg = None,
    author: OptionalAuthorArg = None,
    preset: PresetArg = None,
    font_name: FontNameOptionalArg = None,
    font_size: FontSizeFloatOptionalArg = None,
    line_spacing: LineSpacingOptionalArg = None,
    space_after: SpaceAfterOptionalArg = None,
    margins: MarginsOptionalArg = None,
    header_text: HeaderTextOptionalArg = None,
    footer_text: FooterTextOptionalArg = None,
    page_numbers: PageNumbersArg = False,
    page_size: PageSizeOptionalArg = None,
) -> dict[str, Any]:
    """Create a styled Word document directly from Markdown text in a single pass."""
    normalized_margins = _normalize_margins(margins)
    target = _require_filename(filename)
    with document_context(target, mode="create") as doc:
        res = core_create_from_markdown(
            doc=doc,
            markdown_content=markdown_content,
            title=title,
            author=author,
            preset=preset,
            font_name=font_name,
            font_size=font_size,
            line_spacing=line_spacing,
            space_after=space_after,
            margins=normalized_margins,
            header_text=header_text,
            footer_text=footer_text,
            page_numbers=page_numbers,
            page_size=page_size,
        )

    return BuildDocumentResult(
        status="success",
        filename=target,
        total_elements=res["total_elements"],
        element_counts=res["element_counts"],
        summary=res["summary"],
        message=f"Document '{target}' created from Markdown in a single pass ({res['summary']}).",
    ).model_dump()


@tool_boundary(
    {
        "filename": PathRule(
            PathAccess.DOCX_WRITE, aliases=("file_path",), check_ooxml=False
        )
    },
    operation="batch add content",
)
def batch_add_content(
    elements: ElementsRequiredArg,
    filename: FilenameArg,
) -> dict[str, Any]:
    """Append multiple content blocks (headings, paragraphs, tables, lists) to an existing document in one pass."""
    normalized_elements = _normalize_elements(elements)
    validate_batch_elements(normalized_elements)
    target = _require_filename(filename)
    with document_context(target, mode="write") as doc:
        counts, total, rendered_summary = render_elements_batch(
            doc, normalized_elements
        )
    summary = rendered_summary if rendered_summary else "No elements added"

    return BuildDocumentResult(
        status="success",
        filename=target,
        total_elements=total,
        element_counts=counts,
        summary=summary,
        message=f"Appended {total} elements to '{target}' in a single pass.",
    ).model_dump()
