"""
Footnote and endnote functionality for Word Document Server.
"""

import string
from typing import Any

from docx.document import Document
from docx.shared import Pt

from word_mcp.core.content import validate_paragraph_index
from word_mcp.exception import ValidationError


MAX_FOOTNOTE_START_NUMBER = 10_000
VALID_NUMBERING_FORMATS: tuple[str, ...] = (
    "1, 2, 3",
    "i, ii, iii",
    "a, b, c",
    "*, †, ‡",
)


def validate_numbering_format(numbering_format: str) -> str:
    """Validate that numbering_format is one of the supported footnote formats."""
    if (
        not isinstance(numbering_format, str)
        or numbering_format not in VALID_NUMBERING_FORMATS
    ):
        allowed = ", ".join(repr(fmt) for fmt in VALID_NUMBERING_FORMATS)
        raise ValidationError(
            f"Invalid numbering_format {numbering_format!r}. Supported formats: {allowed}."
        )
    return numbering_format


def core_add_footnote(doc: Document, paragraph_index: int, text: str) -> dict[str, Any]:
    """Add a footnote to a specific paragraph.

    Args:
        doc: Document object.
        paragraph_index: Index of the paragraph.
        text: Text content of the footnote.

    Returns:
        dict: Details of the added footnote.
    """
    paragraphs = doc.paragraphs
    if not paragraphs:
        raise IndexError("Document contains no paragraphs")
    if paragraph_index < 0 or paragraph_index >= len(paragraphs):
        raise IndexError(
            f"Paragraph index {paragraph_index} is out of range (0-{len(paragraphs) - 1})"
        )

    paragraph = paragraphs[paragraph_index]

    # Superscript reference
    run = paragraph.add_run()
    run.text = "¹"
    run.font.superscript = True

    # Add footnote section at the end if it doesn't exist
    found = any(p.text.startswith("Footnotes:") for p in reversed(paragraphs))
    if not found:
        doc.add_paragraph("\n")
        doc.add_paragraph().add_run("Footnotes:").bold = True

    doc.add_paragraph(f"¹ {text}")

    return {
        "footnote_id": 1,  # Placeholder as docx doesn't support real IDs easily
        "footnote_text": text,
        "paragraph_index": paragraph_index,
    }


def core_add_endnote(doc: Document, paragraph_index: int, text: str) -> dict[str, Any]:
    """Add an endnote to a specific paragraph.

    Args:
        doc: Document object.
        paragraph_index: Index of the paragraph.
        text: Text content of the endnote.

    Returns:
        dict: Details of the added endnote.
    """
    paragraphs = doc.paragraphs
    if not paragraphs:
        raise IndexError("Document contains no paragraphs")
    if paragraph_index < 0 or paragraph_index >= len(paragraphs):
        raise IndexError(
            f"Paragraph index {paragraph_index} is out of range (0-{len(paragraphs) - 1})"
        )

    paragraph = paragraphs[paragraph_index]

    run = paragraph.add_run()
    run.text = "*"
    run.font.superscript = True

    # Endnotes section
    found = any(para.text == "Endnotes:" for para in reversed(paragraphs))

    if not found:
        doc.add_page_break()
        doc.add_heading("Endnotes:", level=1)

    doc.add_paragraph(f"* {text}")

    return {"endnote_id": 1, "endnote_text": text, "paragraph_index": paragraph_index}


def core_convert_footnotes_to_endnotes(doc: Document) -> int:
    """
    Convert all footnotes to endnotes in a document.

    Args:
        doc: Document object

    Returns:
        Number of footnotes converted
    """
    # This is a complex operation not fully supported by python-docx
    # Implementing a simplified version

    # Collect all footnotes
    footnotes = []
    for para in doc.paragraphs:
        # This is a simplified implementation
        for run in para.runs:
            if run.font.superscript and run.text.isdigit():
                # This might be a footnote reference
                footnotes.append((para, run.text))

    # Add endnotes section
    if footnotes:
        doc.add_page_break()
        doc.add_heading("Endnotes:", level=1)

        # Add each footnote as an endnote
        for idx, (_para, footnote_num) in enumerate(footnotes):
            doc.add_paragraph(f"{idx + 1}. Converted from footnote {footnote_num}")

    return len(footnotes)


def find_footnote_references(doc: Document) -> list[tuple[int, int, str]]:
    """
    Find all footnote references in a document.

    Args:
        doc: Document object

    Returns:
        List of tuples (paragraph_index, run_index, text) for each footnote reference
    """
    footnote_references: list[tuple[int, int, str]] = []

    for para_idx, para in enumerate(doc.paragraphs):
        for run_idx, run in enumerate(para.runs):
            if run.font.superscript and (run.text.isdigit() or run.text in "¹²³⁴⁵⁶⁷⁸⁹"):
                footnote_references.append((para_idx, run_idx, run.text))

    return footnote_references


def _fill_or_extend_format_symbols(base_list: list[str], count: int) -> list[str]:
    """
    Returns a list of length `count` based on `base_list`.
    If `count` exceeds `base_list`, fills the rest with numeric strings.
    """
    if count <= len(base_list):
        return base_list[:count]
    return base_list + [str(i) for i in range(1, count - len(base_list) + 1)]


def get_format_symbols(numbering_format: str, count: int) -> list[str]:
    """
    Get a list of formatting symbols based on the specified numbering format.

    Args:
        numbering_format: Format for footnote/endnote numbers (e.g., "1, 2, 3", "i, ii, iii", "a, b, c")
        count: Number of symbols needed

    Returns:
        List of formatting symbols
    """
    validate_numbering_format(numbering_format)

    roman_numerals = [
        "i",
        "ii",
        "iii",
        "iv",
        "v",
        "vi",
        "vii",
        "viii",
        "ix",
        "x",
        "xi",
        "xii",
        "xiii",
        "xiv",
        "xv",
        "xvi",
        "xvii",
        "xviii",
        "xix",
        "xx",
    ]
    alphabet = list(string.ascii_lowercase)
    symbols = ["*", "†", "‡", "§", "¶", "||", "**", "††", "‡‡", "§§"]

    if numbering_format == "1, 2, 3":
        return [str(i) for i in range(1, count + 1)]
    elif numbering_format == "i, ii, iii":
        return _fill_or_extend_format_symbols(roman_numerals, count)
    elif numbering_format == "a, b, c":
        return _fill_or_extend_format_symbols(alphabet, count)
    elif numbering_format == "*, †, ‡":
        return _fill_or_extend_format_symbols(symbols, count)
    else:
        validate_numbering_format(numbering_format)
        return [str(i) for i in range(1, count + 1)]


def validate_start_number(start_number: int) -> None:
    """Validate footnote start_number bounds."""
    if start_number < 1 or start_number > MAX_FOOTNOTE_START_NUMBER:
        raise ValueError(
            f"start_number must be between 1 and {MAX_FOOTNOTE_START_NUMBER}, got {start_number}"
        )


def _resolve_footnote_symbol(
    offset: int, start_number: int, format_symbols: list[str]
) -> str:
    idx = offset + start_number - 1
    if 0 <= idx < len(format_symbols):
        return format_symbols[idx]
    return str(idx + 1)


def core_customize_footnote_formatting(
    doc: Document,
    footnote_refs: list[tuple[int, int, str]],
    format_symbols: list[str],
    start_number: int,
    style: str | None = None,
    font_name: str | None = None,
    font_size: int | None = None,
) -> int:
    """
    Apply custom formatting to footnote references and text.

    Args:
        doc: Document object
        footnote_refs: List of footnote references from find_footnote_references()
        format_symbols: List of formatting symbols to use
        start_number: Number to start footnote numbering from
        style: Optional style to apply to footnote text
        font_name: Optional font family to apply to footnote references and entries
        font_size: Optional font size in points to apply to footnote entries

    Returns:
        Number of footnotes formatted
    """
    validate_start_number(start_number)

    paragraphs = doc.paragraphs
    total_paragraphs = len(paragraphs)

    # Update footnote references with new format
    for i, (para_idx, run_idx, _) in enumerate(footnote_refs):
        try:
            symbol = _resolve_footnote_symbol(i, start_number, format_symbols)
            paragraph = paragraphs[para_idx]
            ref_run = paragraph.runs[run_idx]
            ref_run.text = symbol
            if font_name:
                ref_run.font.name = font_name
        except IndexError:
            # Skip if we can't locate the reference
            pass

    # Find footnote section from the end and update
    for para_idx in range(total_paragraphs - 1, -1, -1):
        para = paragraphs[para_idx]
        if para.text.startswith("Footnotes:") or para.text == "Footnotes":
            # Update footnotes with new symbols
            for i in range(len(footnote_refs)):
                footnote_para_idx = para_idx + i + 1
                if footnote_para_idx >= total_paragraphs:
                    break
                footnote_para = paragraphs[footnote_para_idx]

                # Extract and preserve footnote text
                footnote_text = footnote_para.text
                if " " in footnote_text and len(footnote_text) > 2:
                    # Remove the old footnote number/symbol
                    footnote_text = footnote_text.split(" ", 1)[1]

                symbol = _resolve_footnote_symbol(i, start_number, format_symbols)

                # Apply new formatting
                footnote_para.text = f"{symbol} {footnote_text}"

                # Apply style
                if style:
                    footnote_para.style = style
                if font_name or font_size is not None:
                    for run in footnote_para.runs:
                        if font_name:
                            run.font.name = font_name
                        if font_size is not None:
                            run.font.size = Pt(font_size)

            break

    return len(footnote_refs)
