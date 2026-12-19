"""
Header and footer operations for Word Document Server.

This module provides functionality for working with headers and footers
in document sections.
"""

from typing import Literal

from docx.document import Document


def _set_section_part(
    doc: Document,
    part: Literal["header", "footer"],
    text: str,
    section_idx: int = 0,
) -> None:
    """Set the primary header or footer text for a specific section."""
    sections = doc.sections
    if section_idx < 0 or section_idx >= len(sections):
        raise IndexError(
            f"Section index {section_idx} is out of bounds. Document has {len(sections)} sections."
        )

    section = sections[section_idx]
    target = section.header if part == "header" else section.footer

    # Prevent inherited headers/footers if we're explicitly setting one
    target.is_linked_to_previous = False

    # Clear existing content and set new text
    if len(target.paragraphs) > 0:
        target.paragraphs[0].text = text
    else:
        target.add_paragraph(text)


def core_set_section_header(
    doc: Document, text: str, section_idx: int = 0, is_primary: bool = True
) -> None:
    """Set the header text for a specific section.

    Args:
        doc: The Word document object.
        text: The text to add to the header.
        section_idx: The index of the section to modify (default is 0 for the first section).
        is_primary: Legacy compatibility parameter retained in the public signature;
            currently ignored because only the primary section header is supported.

    Raises:
        IndexError: If the section index is out of bounds.
    """
    _ = is_primary
    _set_section_part(doc, "header", text, section_idx=section_idx)


def core_set_section_footer(
    doc: Document, text: str, section_idx: int = 0, is_primary: bool = True
) -> None:
    """Set the footer text for a specific section.

    Args:
        doc: The Word document object.
        text: The text to add to the footer.
        section_idx: The index of the section to modify.
        is_primary: Legacy compatibility parameter retained in the public signature;
            currently ignored because only the primary section footer is supported.

    Raises:
        IndexError: If the section index is out of bounds.
    """
    _ = is_primary
    _set_section_part(doc, "footer", text, section_idx=section_idx)
