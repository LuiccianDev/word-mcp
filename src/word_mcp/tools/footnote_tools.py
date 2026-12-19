"""Footnote and endnote tools for Word Document Server.

These tools handle footnote and endnote functionality,
including adding, customizing, and converting between them.
"""

from __future__ import annotations

from typing import Annotated, Any

from pydantic import Field

from word_mcp.core import (
    core_add_endnote,
    core_add_footnote,
    core_convert_footnotes_to_endnotes,
    core_customize_footnote_formatting,
    find_footnote_references,
    get_format_symbols,
)
from word_mcp.core.document_context import document_context
from word_mcp.core.footnotes import validate_numbering_format, validate_start_number
from word_mcp.models.input_models import (
    FilenameArg,
    FontNameOptionalArg,
    FontSizeIntOptionalArg,
    NumberingFormatArg,
    ParagraphIndexArg,
    StartNumberArg,
)
from word_mcp.models.response_models import (
    EndnoteResult,
    FootnoteResult,
    OperationResult,
)
from word_mcp.validation.document_validators import validate_docx_write


@validate_docx_write("filename")
async def add_footnote_to_document(
    filename: FilenameArg,
    paragraph_index: ParagraphIndexArg,
    footnote_text: Annotated[
        str, Field(min_length=1, description="Text content of the footnote.")
    ],
) -> dict[str, Any]:
    """Add a footnote to a specific paragraph in a Word document."""
    p_index = int(paragraph_index)
    with document_context(filename, mode="write") as doc:
        result = core_add_footnote(doc, p_index, footnote_text)

    return FootnoteResult(
        status="success",
        filename=filename,
        footnote_id=result["footnote_id"],
        footnote_text=footnote_text,
        reference_position=f"paragraph {p_index}",
        message=f"Footnote added to paragraph {p_index} in {filename}",
    ).model_dump()


@validate_docx_write("filename")
async def add_endnote_to_document(
    filename: FilenameArg,
    paragraph_index: ParagraphIndexArg,
    endnote_text: Annotated[
        str, Field(min_length=1, description="Text content of the endnote.")
    ],
) -> dict[str, Any]:
    """Add an endnote to a specific paragraph in a Word document."""
    p_index = int(paragraph_index)
    with document_context(filename, mode="write") as doc:
        result = core_add_endnote(doc, p_index, endnote_text)

    return EndnoteResult(
        status="success",
        filename=filename,
        endnote_id=result["endnote_id"],
        endnote_text=endnote_text,
        reference_position=f"paragraph {p_index}",
        message=f"Endnote added to paragraph {p_index} in {filename}",
    ).model_dump()


@validate_docx_write("filename")
async def convert_footnotes_to_endnotes_in_document(
    filename: FilenameArg,
) -> dict[str, Any]:
    """Convert all footnotes to endnotes in a Word document."""
    with document_context(filename, mode="write") as doc:
        count = core_convert_footnotes_to_endnotes(doc)

    return OperationResult(
        status="success",
        message=f"Converted {count} footnotes to endnotes in {filename}",
        details={"count": count},
    ).model_dump()


@validate_docx_write("filename")
async def customize_footnote_style(
    filename: FilenameArg,
    numbering_format: NumberingFormatArg = "1, 2, 3",
    start_number: StartNumberArg = 1,
    font_name: FontNameOptionalArg = None,
    font_size: FontSizeIntOptionalArg = None,
) -> dict[str, Any]:
    """Customize footnote numbering and formatting in a Word document."""
    validate_numbering_format(numbering_format)
    validate_start_number(start_number)

    with document_context(filename, mode="write") as doc:
        footnote_refs = find_footnote_references(doc)
        format_symbols = get_format_symbols(
            numbering_format, len(footnote_refs) + start_number
        )
        count = core_customize_footnote_formatting(
            doc,
            footnote_refs,
            format_symbols,
            start_number,
            font_name=font_name,
            font_size=font_size,
        )

    return OperationResult(
        status="success",
        message=f"Footnote style and numbering customized in {filename}",
        details={"count": count},
    ).model_dump()
