"""Typed Pydantic v2 input models and Annotated Field aliases for Word MCP tools.

All MCP tool signatures and compound-mode ``action="help"`` schemas derive
their JSON Schema descriptions, closed-domain enums, numeric/length limits,
and discriminated unions from this module.
"""

from __future__ import annotations

from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field


# Numeric bounds mirroring word_mcp.core limits (kept decoupled to avoid circular imports)
MAX_BATCH_ELEMENTS = 5_000
MAX_LIST_DEPTH = 10
MAX_READ_RANGE_CHARS = 50_000
MAX_FOOTNOTE_START_NUMBER = 10_000
MAX_TABLE_ROWS = 5_000
MAX_TABLE_COLS = 100
MAX_TABLE_ROW_LIMIT = 100


# ---------------------------------------------------------------------------
# Closed-domain Literal types
# ---------------------------------------------------------------------------

PresetName = Literal["modern", "formal", "report", "academic", "apa", "compact"]
PageSizeName = Literal["letter", "a4", "legal", "a5"]
OrientationName = Literal["portrait", "landscape"]
BorderStyleName = Literal["none", "single", "double", "thick"]
NumberingFormatName = Literal["1, 2, 3", "i, ii, iii", "a, b, c", "*, †, ‡"]
ResponseFormatName = Literal["markdown", "json"]
AlignmentName = Literal["left", "center", "right", "justify"]
CalloutVariantName = Literal["note", "tip", "important", "warning", "caution"]
TableCellValue = str | int | float | bool | None


# ---------------------------------------------------------------------------
# Nested Pydantic v2 models
# ---------------------------------------------------------------------------


class PageMargins(BaseModel):
    """Custom page margins in centimeters."""

    model_config = ConfigDict(extra="forbid")

    top: float | None = Field(
        default=None,
        ge=0.0,
        le=50.0,
        description="Top page margin in centimeters (0-50).",
    )
    bottom: float | None = Field(
        default=None,
        ge=0.0,
        le=50.0,
        description="Bottom page margin in centimeters (0-50).",
    )
    left: float | None = Field(
        default=None,
        ge=0.0,
        le=50.0,
        description="Left page margin in centimeters (0-50).",
    )
    right: float | None = Field(
        default=None,
        ge=0.0,
        le=50.0,
        description="Right page margin in centimeters (0-50).",
    )


class ListSubItem(BaseModel):
    """Nested child item inside a bullet or numbered list (non-recursive schema)."""

    model_config = ConfigDict(extra="forbid")

    text: str = Field(
        description="Text content of the nested list item (supports inline markdown)."
    )
    level: int | None = Field(
        default=None,
        ge=0,
        le=MAX_LIST_DEPTH,
        description=f"Optional explicit indentation level (0-{MAX_LIST_DEPTH}).",
    )
    children: list[str] | None = Field(
        default=None,
        description="Optional leaf child text items indented one level deeper.",
    )


class ListItem(BaseModel):
    """Structured list item supporting indentation levels or nested child items."""

    model_config = ConfigDict(extra="forbid")

    text: str = Field(
        description="Text content of the list item (supports inline markdown)."
    )
    level: int | None = Field(
        default=None,
        ge=0,
        le=MAX_LIST_DEPTH,
        description=f"Optional indentation depth (0-{MAX_LIST_DEPTH}).",
    )
    children: list[str | ListSubItem] | None = Field(
        default=None,
        description="Optional nested child list items.",
    )


class ReferenceCitation(BaseModel):
    """Structured APA 7 bibliographic citation entry."""

    model_config = ConfigDict(extra="forbid")

    authors: str | None = Field(
        default=None,
        description="Author(s) in citation format (for example, 'Smith, J.').",
    )
    year: str | int | None = Field(
        default=None,
        description="Publication year.",
    )
    title: str | None = Field(
        default=None,
        description="Title of the cited work.",
    )
    source: str | None = Field(
        default=None,
        description="Journal, publisher, or publication source.",
    )
    doi: str | None = Field(
        default=None,
        description="Digital Object Identifier (DOI).",
    )
    url: str | None = Field(
        default=None,
        description="Source URL when no DOI is provided.",
    )


# ---------------------------------------------------------------------------
# DocumentElement discriminated union (11 supported element types)
# ---------------------------------------------------------------------------


class HeadingElement(BaseModel):
    """Heading block rendered with Word Heading 1-9 styles."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["heading"] = Field(description="Element type discriminator.")
    text: str = Field(description="Heading text content.")
    level: int = Field(
        default=1,
        ge=1,
        le=9,
        description="Heading level from 1 (top-level) to 9.",
    )
    alignment: AlignmentName | None = Field(
        default=None,
        description="Optional paragraph alignment ('left', 'center', 'right', 'justify').",
    )


class ParagraphElement(BaseModel):
    """Body paragraph supporting inline **bold**, *italic*, and [label](url) markdown."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["paragraph"] = Field(description="Element type discriminator.")
    text: str = Field(
        description="Paragraph text (supports **bold**, *italic*, and [label](url) links)."
    )
    alignment: AlignmentName | None = Field(
        default=None,
        description="Optional paragraph alignment ('left', 'center', 'right', 'justify').",
    )
    space_after: float | None = Field(
        default=None,
        ge=0.0,
        description="Space after the paragraph in points.",
    )
    line_spacing: float | None = Field(
        default=None,
        gt=0.0,
        description="Line spacing multiplier (for example, 1.15, 1.5, 2.0).",
    )
    bold: bool | None = Field(
        default=None,
        description="Apply bold formatting to all runs in the paragraph.",
    )
    italic: bool | None = Field(
        default=None,
        description="Apply italic formatting to all runs in the paragraph.",
    )


class TableElement(BaseModel):
    """Structured table block with optional bold header row and data rows."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["table"] = Field(description="Element type discriminator.")
    headers: list[TableCellValue] = Field(
        default_factory=list,
        description="Optional list of column header cell values.",
    )
    rows: list[list[TableCellValue]] = Field(
        default_factory=list,
        description="2D list of table body rows and cell values.",
    )
    style: str = Field(
        default="Table Grid",
        description="Word table style name (default: 'Table Grid').",
    )


class BulletListElement(BaseModel):
    """Unordered bulleted list block."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["bullet_list"] = Field(description="Element type discriminator.")
    items: list[str | ListItem] = Field(
        description="Ordered list of plain text strings or structured nested list items."
    )


class NumberedListElement(BaseModel):
    """Ordered numbered list block."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["numbered_list"] = Field(description="Element type discriminator.")
    items: list[str | ListItem] = Field(
        description="Ordered list of plain text strings or structured nested list items."
    )


class PageBreakElement(BaseModel):
    """Hard page break block."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["page_break"] = Field(description="Element type discriminator.")


class CalloutElement(BaseModel):
    """Indented callout quote or shaded GitHub-style alert box."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["callout"] = Field(description="Element type discriminator.")
    text: str = Field(
        description="Body text of the callout (supports inline markdown)."
    )
    title: str | None = Field(
        default=None,
        description="Optional bold title or header label for the callout.",
    )
    variant: CalloutVariantName | None = Field(
        default=None,
        description="Optional shaded alert variant ('note', 'tip', 'important', 'warning', 'caution').",
    )


class ImageElement(BaseModel):
    """Embedded image block with optional width, alignment, and italic caption."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["image"] = Field(description="Element type discriminator.")
    path: str = Field(
        min_length=1,
        description="Path to an image file inside WORD_MCP_DIRS.",
    )
    width: float | None = Field(
        default=None,
        gt=0.0,
        description="Optional image width in inches (must be positive).",
    )
    caption: str | None = Field(
        default=None,
        description="Optional italic caption rendered below the image.",
    )
    alignment: AlignmentName = Field(
        default="center",
        description="Horizontal alignment for the image and caption (default: 'center').",
    )


class TocElement(BaseModel):
    """Native Word Table of Contents field configured to auto-update on open."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["toc"] = Field(description="Element type discriminator.")
    title: str = Field(
        default="Table of Contents",
        description="Heading text displayed above the Table of Contents field.",
    )
    max_level: int = Field(
        default=3,
        ge=1,
        le=9,
        description="Maximum heading level included in the Table of Contents (1-9).",
    )
    page_break: bool = Field(
        default=True,
        description="Insert a page break immediately after the Table of Contents.",
    )


class ReferencesElement(BaseModel):
    """Hanging-indent bibliographic references section (APA 7 compatible)."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["references"] = Field(description="Element type discriminator.")
    items: list[str | ReferenceCitation] = Field(
        description="List of plain-text references or structured APA 7 citation objects."
    )
    title: str = Field(
        default="References",
        description="Heading text for the references section.",
    )
    level: int = Field(
        default=1,
        ge=1,
        le=9,
        description="Heading level for the references title (1-9).",
    )
    include_heading: bool = Field(
        default=True,
        description="Whether to insert a heading before the reference entries.",
    )
    hanging_indent_cm: float = Field(
        default=1.27,
        ge=0.0,
        description="Hanging indent in centimeters (default: 1.27 cm / 0.5 in).",
    )


class TitleBlockElement(BaseModel):
    """Centered cover title block with optional subtitle and metadata line."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["title_block"] = Field(description="Element type discriminator.")
    title: str | None = Field(
        default=None,
        description="Primary document title.",
    )
    subtitle: str | None = Field(
        default=None,
        description="Optional document subtitle.",
    )
    author: str | None = Field(
        default=None,
        description="Optional author name displayed in the metadata line.",
    )
    institution: str | None = Field(
        default=None,
        description="Optional organization or institution name.",
    )
    date: str | None = Field(
        default=None,
        description="Optional date string displayed in the metadata line.",
    )


DocumentElement = Annotated[
    HeadingElement
    | ParagraphElement
    | TableElement
    | BulletListElement
    | NumberedListElement
    | PageBreakElement
    | CalloutElement
    | ImageElement
    | TocElement
    | ReferencesElement
    | TitleBlockElement,
    Field(discriminator="type"),
]


# ---------------------------------------------------------------------------
# BatchEditOperation discriminated union (4 supported edit operations)
# ---------------------------------------------------------------------------


class ReplaceTextOp(BaseModel):
    """Replace all occurrences of a text string across paragraphs, tables, headers, and footers."""

    model_config = ConfigDict(extra="forbid")

    op: Literal["replace_text"] = Field(description="Operation discriminator.")
    old_text: str = Field(
        min_length=1,
        description="Non-empty text substring to search for.",
    )
    new_text: str = Field(
        description="Replacement text string.",
    )


class ReplaceParagraphOp(BaseModel):
    """Replace the entire text content of a paragraph by 0-based index."""

    model_config = ConfigDict(extra="forbid")

    op: Literal["replace_paragraph"] = Field(description="Operation discriminator.")
    paragraph_index: int = Field(
        ge=0,
        description="0-based index of the target paragraph.",
    )
    text: str = Field(
        description="New text content for the paragraph.",
    )


class DeleteParagraphOp(BaseModel):
    """Delete a paragraph by 0-based index."""

    model_config = ConfigDict(extra="forbid")

    op: Literal["delete_paragraph"] = Field(description="Operation discriminator.")
    paragraph_index: int = Field(
        ge=0,
        description="0-based index of the paragraph to delete.",
    )


class InsertAfterParagraphOp(BaseModel):
    """Insert a new paragraph immediately after a target paragraph index."""

    model_config = ConfigDict(extra="forbid")

    op: Literal["insert_after_paragraph"] = Field(
        description="Operation discriminator."
    )
    paragraph_index: int = Field(
        ge=0,
        description="0-based index of the paragraph after which to insert.",
    )
    text: str = Field(
        description="Text content of the inserted paragraph.",
    )
    style: str | None = Field(
        default=None,
        description="Optional Word paragraph style name (falls back to 'Normal' if missing).",
    )


BatchEditOperation = Annotated[
    ReplaceTextOp | ReplaceParagraphOp | DeleteParagraphOp | InsertAfterParagraphOp,
    Field(discriminator="op"),
]


# ---------------------------------------------------------------------------
# Reusable Annotated[..., Field(...)] parameter aliases
# ---------------------------------------------------------------------------

FilenameArg = Annotated[
    str,
    Field(
        min_length=1,
        description="Path to the .docx document inside WORD_MCP_DIRS.",
    ),
]
OptionalTitleArg = Annotated[
    str | None,
    Field(description="Optional document title metadata."),
]
OptionalAuthorArg = Annotated[
    str | None,
    Field(description="Optional document author metadata."),
]
PresetArg = Annotated[
    PresetName | None,
    Field(
        description="Visual typography and layout preset ('modern', 'formal', 'report', 'academic', 'apa', 'compact'). Defaults to 'modern'."
    ),
]
PageSizeOptionalArg = Annotated[
    PageSizeName | None,
    Field(
        description="Standard page size ('letter', 'a4', 'legal', 'a5'). Defaults to the active preset's page size."
    ),
]
PageSizeArg = Annotated[
    PageSizeName,
    Field(description="Standard page size ('letter', 'a4', 'legal', 'a5')."),
]
OrientationOptionalArg = Annotated[
    OrientationName | None,
    Field(
        description="Page orientation ('portrait' or 'landscape'). Defaults to 'portrait'."
    ),
]
OrientationArg = Annotated[
    OrientationName,
    Field(description="Page orientation ('portrait' or 'landscape')."),
]
FontNameOptionalArg = Annotated[
    str | None,
    Field(
        description="Optional font family name (for example, 'Calibri', 'Times New Roman', 'Arial')."
    ),
]
FontSizeFloatOptionalArg = Annotated[
    float | None,
    Field(
        gt=0.0,
        le=1638.0,
        description="Optional base body font size in points (for example, 11.0, 12.0).",
    ),
]
FontSizeIntOptionalArg = Annotated[
    int | None,
    Field(
        ge=1,
        le=1638,
        description="Optional font size in points (1-1638).",
    ),
]
LineSpacingOptionalArg = Annotated[
    float | None,
    Field(
        gt=0.0,
        description="Optional line spacing multiplier (for example, 1.15, 1.5, 2.0).",
    ),
]
SpaceAfterOptionalArg = Annotated[
    float | None,
    Field(
        ge=0.0,
        description="Optional spacing after paragraphs in points (for example, 6.0).",
    ),
]
MarginsOptionalArg = Annotated[
    PageMargins | None,
    Field(
        description="Optional custom page margins in centimeters ({top, bottom, left, right})."
    ),
]
HeaderTextOptionalArg = Annotated[
    str | None,
    Field(description="Optional running header text applied to document sections."),
]
FooterTextOptionalArg = Annotated[
    str | None,
    Field(description="Optional running footer text applied to document sections."),
]
PageNumbersArg = Annotated[
    bool,
    Field(
        description="When true, inserts a native Word dynamic PAGE number field in the footer."
    ),
]
ElementsOptionalArg = Annotated[
    list[DocumentElement] | None,
    Field(
        max_length=MAX_BATCH_ELEMENTS,
        description=f"Ordered list of typed document elements to render (max {MAX_BATCH_ELEMENTS}).",
    ),
]
ElementsRequiredArg = Annotated[
    list[DocumentElement],
    Field(
        min_length=1,
        max_length=MAX_BATCH_ELEMENTS,
        description=f"Non-empty ordered list of typed document elements to append (max {MAX_BATCH_ELEMENTS}).",
    ),
]
MarkdownContentArg = Annotated[
    str,
    Field(
        description="Markdown text supporting headings, lists, tables, blockquotes, GitHub alerts (> [!NOTE]), and inline formatting."
    ),
]
ResponseFormatArg = Annotated[
    ResponseFormatName,
    Field(description="Preferred response metadata format ('markdown' or 'json')."),
]
ParagraphIndexArg = Annotated[
    int,
    Field(ge=0, description="0-based index of the target paragraph."),
]
SectionIndexArg = Annotated[
    int,
    Field(ge=0, description="0-based index of the target document section."),
]
TableIndexArg = Annotated[
    int,
    Field(ge=0, description="0-based index of the target table."),
]
TableIndexOptionalArg = Annotated[
    int | None,
    Field(
        ge=0,
        description="Optional 0-based table index to inspect a single table instead of all tables.",
    ),
]
HeadingLevelArg = Annotated[
    int,
    Field(ge=1, le=9, description="Heading level from 1 (highest) to 9."),
]
TableRowsArg = Annotated[
    int,
    Field(
        ge=1,
        le=MAX_TABLE_ROWS,
        description=f"Number of table rows (1-{MAX_TABLE_ROWS}).",
    ),
]
TableColsArg = Annotated[
    int,
    Field(
        ge=1,
        le=MAX_TABLE_COLS,
        description=f"Number of table columns (1-{MAX_TABLE_COLS}).",
    ),
]
TableDataOptionalArg = Annotated[
    list[list[TableCellValue]] | None,
    Field(
        description="Optional 2D list of cell values (string, number, boolean, or null) to populate the table."
    ),
]
BorderStyleOptionalArg = Annotated[
    BorderStyleName | None,
    Field(
        description="Optional cell border style ('none', 'single', 'double', 'thick')."
    ),
]
NumberingFormatArg = Annotated[
    NumberingFormatName,
    Field(
        description="Footnote numbering format ('1, 2, 3', 'i, ii, iii', 'a, b, c', or '*, †, ‡')."
    ),
]
StartNumberArg = Annotated[
    int,
    Field(
        ge=1,
        le=MAX_FOOTNOTE_START_NUMBER,
        description=f"Starting footnote number (1-{MAX_FOOTNOTE_START_NUMBER}).",
    ),
]
BatchEditOperationsArg = Annotated[
    list[BatchEditOperation],
    Field(
        min_length=1,
        description="Non-empty list of sequential batch edit operations discriminated by 'op'.",
    ),
]
ReadRangeMaxCharsArg = Annotated[
    int,
    Field(
        ge=1,
        le=MAX_READ_RANGE_CHARS,
        description=f"Maximum total characters to return (1-{MAX_READ_RANGE_CHARS}).",
    ),
]
TableRowLimitArg = Annotated[
    int,
    Field(
        ge=1,
        le=MAX_TABLE_ROW_LIMIT,
        description=f"Maximum number of rows to return per table (1-{MAX_TABLE_ROW_LIMIT}).",
    ),
]
PasswordArg = Annotated[
    str,
    Field(min_length=1, description="Non-empty document protection password."),
]
OptionalPasswordArg = Annotated[
    str | None,
    Field(
        description="Optional password used to verify encrypted or restricted documents."
    ),
]


__all__ = [
    "AlignmentName",
    "BatchEditOperation",
    "BatchEditOperationsArg",
    "BorderStyleName",
    "BorderStyleOptionalArg",
    "BulletListElement",
    "CalloutElement",
    "CalloutVariantName",
    "DeleteParagraphOp",
    "DocumentElement",
    "ElementsOptionalArg",
    "ElementsRequiredArg",
    "FilenameArg",
    "FontNameOptionalArg",
    "FontSizeFloatOptionalArg",
    "FontSizeIntOptionalArg",
    "FooterTextOptionalArg",
    "HeaderTextOptionalArg",
    "HeadingElement",
    "HeadingLevelArg",
    "ImageElement",
    "InsertAfterParagraphOp",
    "LineSpacingOptionalArg",
    "ListItem",
    "ListSubItem",
    "MarginsOptionalArg",
    "MarkdownContentArg",
    "NumberedListElement",
    "NumberingFormatArg",
    "NumberingFormatName",
    "OptionalAuthorArg",
    "OptionalPasswordArg",
    "OptionalTitleArg",
    "OrientationArg",
    "OrientationName",
    "OrientationOptionalArg",
    "PageBreakElement",
    "PageMargins",
    "PageNumbersArg",
    "PageSizeArg",
    "PageSizeName",
    "PageSizeOptionalArg",
    "ParagraphElement",
    "ParagraphIndexArg",
    "PasswordArg",
    "PresetArg",
    "PresetName",
    "ReadRangeMaxCharsArg",
    "ReferenceCitation",
    "ReferencesElement",
    "ReplaceParagraphOp",
    "ReplaceTextOp",
    "ResponseFormatArg",
    "ResponseFormatName",
    "SectionIndexArg",
    "SpaceAfterOptionalArg",
    "StartNumberArg",
    "TableCellValue",
    "TableColsArg",
    "TableDataOptionalArg",
    "TableElement",
    "TableIndexArg",
    "TableIndexOptionalArg",
    "TableRowLimitArg",
    "TableRowsArg",
    "TitleBlockElement",
    "TocElement",
]
