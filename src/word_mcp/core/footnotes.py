"""
Footnote and endnote functionality for Word Document Server.
"""

import string
from typing import Any

from docx.document import Document
from docx.shared import Pt


MAX_FOOTNOTE_START_NUMBER = 10_000


def core_add_footnote(doc: Document, paragraph_index: int, text: str) -> dict[str, Any]:
    """Add a footnote to a specific paragraph.

    Args:
        doc: Document object.
        paragraph_index: Index of the paragraph.
        text: Text content of the footnote.

    Returns:
        dict: Details of the added footnote.
    """
    if paragraph_index < 0 or paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range.")

    paragraph = doc.paragraphs[paragraph_index]

    # Superscript reference
    run = paragraph.add_run()
    run.text = "¹"
    run.font.superscript = True

    # Add footnote section at the end if it doesn't exist
    found = False
    for p in doc.paragraphs:
        if p.text.startswith("Footnotes:"):
            found = True
            break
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
    if paragraph_index < 0 or paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range.")

    paragraph = doc.paragraphs[paragraph_index]

    run = paragraph.add_run()
    run.text = "*"
    run.font.superscript = True

    # Endnotes section
    found = False
    for para in doc.paragraphs:
        if para.text == "Endnotes:":
            found = True
            break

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

    if numbering_format == "i, ii, iii":
        return _fill_or_extend_format_symbols(roman_numerals, count)
    elif numbering_format == "a, b, c":
        return _fill_or_extend_format_symbols(alphabet, count)
    elif numbering_format == "*, †, ‡":
        return _fill_or_extend_format_symbols(symbols, count)
    else:  # Default to numeric strings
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


def _update_footnote_references(
    doc: Document,
    footnote_refs: list[tuple[int, int, str]],
    format_symbols: list[str],
    start_number: int,
    font_name: str | None,
) -> None:
    """Update inline footnote reference runs with resolved symbols and optional font."""
    paragraphs = doc.paragraphs
    for i, (para_idx, run_idx, _) in enumerate(footnote_refs):
        if not (0 <= para_idx < len(paragraphs)):
            continue
        runs = paragraphs[para_idx].runs
        if not (0 <= run_idx < len(runs)):
            continue
        ref_run = runs[run_idx]
        ref_run.text = _resolve_footnote_symbol(i, start_number, format_symbols)
        if font_name:
            ref_run.font.name = font_name


def _find_footnote_section_index(doc: Document) -> int | None:
    """Return the paragraph index of the footnotes heading, or None if absent."""
    for para_idx, para in enumerate(doc.paragraphs):
        if para.text.startswith("Footnotes:") or para.text == "Footnotes":
            return para_idx
    return None


def _format_footnote_entry(
    para: Any,
    symbol: str,
    style: str | None,
    font_name: str | None,
    font_size: int | None,
) -> None:
    """Update a single footnote entry paragraph with a new symbol and formatting."""
    footnote_text = para.text
    if " " in footnote_text and len(footnote_text) > 2:
        footnote_text = footnote_text.split(" ", 1)[1]

    para.text = f"{symbol} {footnote_text}"
    if style:
        para.style = style
    if not font_name and font_size is None:
        return
    for run in para.runs:
        if font_name:
            run.font.name = font_name
        if font_size is not None:
            run.font.size = Pt(font_size)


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
    _update_footnote_references(
        doc, footnote_refs, format_symbols, start_number, font_name
    )

    section_idx = _find_footnote_section_index(doc)
    if section_idx is None:
        return len(footnote_refs)

    paragraphs = doc.paragraphs
    for i in range(len(footnote_refs)):
        footnote_para_idx = section_idx + i + 1
        if footnote_para_idx >= len(paragraphs):
            break
        symbol = _resolve_footnote_symbol(i, start_number, format_symbols)
        _format_footnote_entry(
            paragraphs[footnote_para_idx], symbol, style, font_name, font_size
        )

    return len(footnote_refs)
