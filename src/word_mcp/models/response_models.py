"""Pydantic models for structured output in MCP Word Server.

These models provide typed, documented responses for all MCP tools,
enabling verifiable output schemas and programmatic processing.
"""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class CoreProperties(BaseModel):
    """Core OOXML metadata properties of a Word document."""

    author: str | None = Field(default=None, description="Document author")
    title: str | None = Field(default=None, description="Document title")
    subject: str | None = Field(default=None, description="Document subject")
    keywords: str | None = Field(default=None, description="Document keywords")
    comments: str | None = Field(default=None, description="Document comments")
    category: str | None = Field(default=None, description="Document category")
    last_modified_by: str | None = Field(default=None, description="Last modified by")
    created: str | None = Field(
        default=None, description="Creation timestamp in ISO 8601 format"
    )
    modified: str | None = Field(
        default=None, description="Last modification timestamp in ISO 8601 format"
    )


class DocumentInfoProperties(CoreProperties):
    """Core metadata properties combined with file-level document details."""

    filename: str = Field(description="Base filename of the Word document")
    path: str = Field(description="Absolute path to the Word document")
    size_kb: float = Field(description="File size in kilobytes")


class DocumentInfo(BaseModel):
    """Information about a Word document."""

    result_type: Literal["document_info"] = Field(
        default="document_info", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    properties: DocumentInfoProperties = Field(
        description="Document metadata and file properties"
    )
    response_format: str = Field(
        default="markdown", description="Requested response format"
    )


class CorePropertiesResult(BaseModel):
    """Result of reading core metadata properties of a document."""

    result_type: Literal["core_properties"] = Field(
        default="core_properties", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    properties: CoreProperties = Field(description="Core document metadata properties")
    filename: str = Field(description="Path to the document")


class DocumentText(BaseModel):
    """Text content extracted from a Word document."""

    result_type: Literal["document_text"] = Field(
        default="document_text", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    text: str = Field(description="Extracted paragraph and table text content")


class OutlineParagraph(BaseModel):
    """Preview entry for a paragraph in a document outline or range."""

    index: int = Field(description="Zero-based paragraph index")
    text: str = Field(description="Paragraph text or truncated preview")
    style: str = Field(description="Paragraph style name")


class OutlineTable(BaseModel):
    """Preview entry for a table in a document outline."""

    index: int = Field(description="Zero-based table index")
    rows: int = Field(description="Number of rows")
    columns: int = Field(description="Number of columns")
    preview: list[list[str]] = Field(
        default_factory=list, description="Bounded preview of leading rows and columns"
    )


class DocumentOutline(BaseModel):
    """Structure outline of a Word document."""

    result_type: Literal["document_outline"] = Field(
        default="document_outline", description="Response type discriminator"
    )
    paragraphs: list[OutlineParagraph] = Field(
        default_factory=list, description="Non-empty paragraph previews"
    )
    tables: list[OutlineTable] = Field(
        default_factory=list, description="Table structure previews"
    )


class DocumentListItem(BaseModel):
    """Information about a Word document in a list."""

    name: str = Field(description="Document filename")
    path: str = Field(description="Full path to document")
    size_kb: float = Field(description="File size in kilobytes")
    source_directory: str = Field(description="Directory where document was found")


class PaginationInfo(BaseModel):
    """Pagination metadata for document listings."""

    page: int = Field(description="Current page number")
    page_size: int = Field(description="Number of documents per page")
    total: int = Field(description="Total number of documents found")
    has_more: bool = Field(description="Whether more results exist")


class PaginatedDocumentList(BaseModel):
    """Paginated list of Word documents."""

    result_type: Literal["document_list"] = Field(
        default="document_list", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Status of the operation"
    )
    message: str = Field(description="Human-readable status message")
    documents: list[DocumentListItem] = Field(
        default_factory=list, description="List of documents"
    )
    pagination: PaginationInfo = Field(description="Pagination metadata")
    response_format: str = Field(
        default="markdown", description="Requested response format"
    )


class CopyDocumentResult(BaseModel):
    """Result of copying a Word document."""

    result_type: Literal["copy_document"] = Field(
        default="copy_document", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    message: str = Field(description="Result message")
    destination_path: str = Field(description="Path to the copied document")


class MergeDocumentsResult(BaseModel):
    """Result of merging multiple Word documents."""

    result_type: Literal["merge_documents"] = Field(
        default="merge_documents", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    message: str = Field(description="Result message")
    file_path: str = Field(description="Path to the merged document")


class OperationResult(BaseModel):
    """Standard operation result for successful operations."""

    result_type: Literal["operation"] = Field(
        default="operation", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Status (always 'success')"
    )
    message: str = Field(description="Human-readable success message")
    details: dict[str, Any] | None = Field(
        default=None, description="Additional operation details"
    )


class DocumentActionResult(BaseModel):
    """Standard result for document mutations that return status, message, and filename."""

    result_type: Literal["document_action"] = Field(
        default="document_action", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    message: str = Field(description="Human-readable result message")
    filename: str = Field(description="Path to the modified document")


class OperationError(BaseModel):
    """Structured error response for failed operations."""

    result_type: Literal["error"] = Field(
        default="error", description="Response type discriminator"
    )
    status: Literal["error"] = Field(
        default="error", description="Status (always 'error')"
    )
    error_type: str = Field(description="Type of error")
    message: str = Field(description="Error message")
    suggestion: str | None = Field(default=None, description="Suggested solution")
    recoverable: bool = Field(
        default=True, description="Whether operation can be retried"
    )
    details: dict[str, Any] | None = Field(
        default=None, description="Additional error details"
    )


class HeadingResult(BaseModel):
    """Result of adding a heading to a document."""

    result_type: Literal["heading"] = Field(
        default="heading", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    heading_text: str = Field(description="Text of the heading added")
    heading_level: int = Field(description="Level of the heading")
    message: str = Field(description="Result message")


class ParagraphResult(BaseModel):
    """Result of adding a paragraph to a document."""

    result_type: Literal["paragraph"] = Field(
        default="paragraph", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    paragraph_text: str = Field(description="Text of paragraph added")
    style_applied: str | None = Field(
        default=None, description="Style applied to paragraph"
    )
    message: str = Field(description="Result message")


class TableResult(BaseModel):
    """Result of adding a table to a document."""

    result_type: Literal["table"] = Field(
        default="table", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    rows: int = Field(description="Number of rows")
    columns: int = Field(description="Number of columns")
    data_rows: int | None = Field(default=None, description="Number of data rows added")
    message: str = Field(description="Result message")


class PictureResult(BaseModel):
    """Result of adding a picture to a document."""

    result_type: Literal["picture"] = Field(
        default="picture", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    image_name: str = Field(description="Filename of the image added")
    image_path: str = Field(description="Full path to the image")
    width_inches: float | None = Field(
        default=None, description="Width in inches if specified"
    )
    message: str = Field(description="Result message")


class TableOfContentsResult(BaseModel):
    """Result of adding a table of contents to a document."""

    result_type: Literal["table_of_contents"] = Field(
        default="table_of_contents", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    title: str = Field(description="Title of TOC")
    entry_count: int = Field(description="Number of entries in TOC")
    max_level: int = Field(description="Maximum heading level included")
    message: str = Field(description="Result message")


class BatchEditOperationResult(BaseModel):
    """Summary of one applied operation inside batch_edit_document."""

    op: str = Field(description="Applied edit operation name")
    replacements: int | None = Field(
        default=None, description="Replacement count for replace_text operations"
    )
    paragraph_index: int | None = Field(
        default=None, description="Target paragraph index for paragraph operations"
    )


class BatchEditResult(BaseModel):
    """Result of applying multiple content edits in a single pass."""

    result_type: Literal["batch_edit"] = Field(
        default="batch_edit", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    message: str = Field(description="Result message")
    applied_count: int = Field(description="Number of edit operations applied")
    operations: list[BatchEditOperationResult] = Field(
        default_factory=list, description="Per-operation results"
    )


class TextFormatResult(BaseModel):
    """Result of formatting text in a document."""

    result_type: Literal["text_format"] = Field(
        default="text_format", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    paragraph_index: int = Field(description="Index of formatted paragraph")
    text_formatted: str = Field(description="Text that was formatted")
    formatting_applied: dict[str, Any] = Field(description="Formatting options applied")
    message: str = Field(description="Result message")


class StyleResult(BaseModel):
    """Result of creating a custom style."""

    result_type: Literal["style"] = Field(
        default="style", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    style_name: str = Field(description="Name of style created")
    style_type: str = Field(description="Type of style (paragraph, character, etc.)")
    font_properties: dict[str, Any] = Field(
        description="Font properties applied to style"
    )
    message: str = Field(description="Result message")


class TableFormatResult(BaseModel):
    """Result of formatting a table."""

    result_type: Literal["table_format"] = Field(
        default="table_format", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    table_index: int = Field(description="Index of formatted table")
    header_row_applied: bool = Field(
        description="Whether header row formatting was applied"
    )
    border_style: str | None = Field(default=None, description="Border style applied")
    shading_applied: bool = Field(description="Whether shading was applied")
    message: str = Field(description="Result message")


class PDFResult(BaseModel):
    """Result of converting a document to PDF."""

    result_type: Literal["pdf"] = Field(
        default="pdf", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    message: str = Field(description="Result message")
    pdf_path: str = Field(description="Path to output PDF file")


class FootnoteResult(BaseModel):
    """Result of adding a footnote to a document."""

    result_type: Literal["footnote"] = Field(
        default="footnote", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    footnote_id: int = Field(description="ID of footnote added")
    footnote_text: str = Field(description="Text of the footnote")
    reference_position: str = Field(description="Location of footnote reference")
    message: str = Field(description="Result message")


class EndnoteResult(BaseModel):
    """Result of adding an endnote to a document."""

    result_type: Literal["endnote"] = Field(
        default="endnote", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    endnote_id: int = Field(description="ID of endnote added")
    endnote_text: str = Field(description="Text of the endnote")
    reference_position: str = Field(description="Location of endnote reference")
    message: str = Field(description="Result message")


class ProtectionResult(BaseModel):
    """Result of protecting, unprotecting, signing, or verifying a document."""

    result_type: Literal["protection"] = Field(
        default="protection", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    protection_type: str = Field(description="Type of protection applied or verified")
    success: bool = Field(description="Whether operation or verification succeeded")
    message: str = Field(description="Result message")


class ParagraphDetail(BaseModel):
    """Metadata and text content of a single paragraph."""

    index: int = Field(description="Zero-based index of the paragraph")
    text: str = Field(description="Text content of paragraph")
    style: str = Field(description="Style applied to paragraph")
    is_heading: bool = Field(description="Whether the paragraph uses a Heading style")


class ParagraphTextResult(BaseModel):
    """Result of getting text from a specific paragraph."""

    result_type: Literal["paragraph_text"] = Field(
        default="paragraph_text", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    paragraph: ParagraphDetail = Field(description="Paragraph text and metadata")


class TextMatchOccurrence(BaseModel):
    """Single text match location within a document."""

    location: str = Field(description="Paragraph or table cell location")
    position: int = Field(description="Character offset of match")
    match: str = Field(description="Matched text")
    context: str = Field(description="Surrounding context snippet")


class TextSearchDetails(BaseModel):
    """Bounded search results returned by find_text_in_document."""

    query: str = Field(description="Text that was searched")
    match_case: bool = Field(description="Whether case-sensitive matching was used")
    whole_word: bool = Field(description="Whether whole word matching was used")
    occurrences: list[TextMatchOccurrence] = Field(
        default_factory=list, description="Matched occurrences"
    )
    total_count: int = Field(description="Total number of matches found")
    truncated: bool = Field(description="Whether occurrences were capped")


class TextSearchResult(BaseModel):
    """Result of searching for text in a document."""

    result_type: Literal["text_search"] = Field(
        default="text_search", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    search_results: TextSearchDetails = Field(description="Bounded search results")


class ReadDocumentRangeResult(BaseModel):
    """Result of reading a context-bounded range of paragraphs."""

    result_type: Literal["read_range"] = Field(
        default="read_range", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    paragraphs: list[OutlineParagraph] = Field(
        default_factory=list, description="Paragraphs in the requested range"
    )
    total_paragraphs: int = Field(description="Total paragraphs in the document")
    returned_count: int = Field(description="Number of paragraphs returned")
    truncated: bool = Field(description="Whether output was truncated by max_chars")
    next_index: int | None = Field(
        default=None, description="Next paragraph index to continue reading"
    )
    section_found: bool | None = Field(
        default=None, description="Whether section_heading was found when requested"
    )


class TableSummary(BaseModel):
    """Bounded summary and optional paginated rows for a single table."""

    table_index: int = Field(description="Zero-based table index")
    row_count: int = Field(description="Total number of rows")
    col_count: int = Field(description="Total number of columns")
    headers: list[str] = Field(
        default_factory=list, description="First row cell values"
    )
    rows: list[list[str]] | None = Field(
        default=None, description="Paginated table rows when include_rows is True"
    )
    row_offset: int | None = Field(
        default=None, description="Starting row offset when include_rows is True"
    )
    truncated: bool | None = Field(
        default=None, description="Whether more rows exist beyond the page"
    )
    cells_truncated: bool | None = Field(
        default=None, description="Whether any cell text was clipped"
    )


class DocumentTablesResult(BaseModel):
    """Result of inspecting document tables."""

    result_type: Literal["document_tables"] = Field(
        default="document_tables", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the document")
    total_tables: int = Field(description="Total number of tables in the document")
    tables: list[TableSummary] = Field(
        default_factory=list, description="Table summaries"
    )


class BuildDocumentResult(BaseModel):
    """Result of building a composite document in a single pass."""

    result_type: Literal["build_document"] = Field(
        default="build_document", description="Response type discriminator"
    )
    status: Literal["success"] = Field(
        default="success", description="Operation status"
    )
    filename: str = Field(description="Path to the created/modified document")
    total_elements: int = Field(description="Total number of elements processed")
    element_counts: dict[str, int] = Field(
        default_factory=dict,
        description="Counts of each element type (headings, paragraphs, tables, etc.)",
    )
    summary: str = Field(description="Concise description of the created structure")
    message: str = Field(description="Status message")


class CompoundOptionalParam(BaseModel):
    """Schema metadata for an optional parameter in compound action help."""

    type: str = Field(description="Parameter type name")
    default: Any = Field(description="Default parameter value")


class CompoundActionHelp(BaseModel):
    """Parameter schema for a single compound action."""

    description: str = Field(description="Action summary")
    required: dict[str, str] = Field(
        default_factory=dict, description="Required parameters and their type names"
    )
    optional: dict[str, CompoundOptionalParam] = Field(
        default_factory=dict,
        description="Optional parameters with their type names and defaults",
    )


class CompoundHelpResult(BaseModel):
    """Help schema response returned by compound tools for action='help'."""

    result_type: Literal["compound_help"] = Field(
        default="compound_help", description="Response type discriminator"
    )
    tool: str = Field(description="Compound tool name")
    actions: dict[str, CompoundActionHelp] | None = Field(
        default=None, description="Action schemas keyed by action name"
    )
    aliases: dict[str, str] | None = Field(
        default=None, description="Parameter alias mapping"
    )
    hint: str | None = Field(default=None, description="Usage hint")
    action: str | None = Field(default=None, description="Single inspected action name")
    description: str | None = Field(
        default=None, description="Summary for single inspected action"
    )
    required: dict[str, str] | None = Field(
        default=None, description="Required parameters for single inspected action"
    )
    optional: dict[str, CompoundOptionalParam] | None = Field(
        default=None, description="Optional parameters for single inspected action"
    )
