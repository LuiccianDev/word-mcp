"""
Header and footer operations for Word Document Server.

This module provides functionality for working with headers and footers
in document sections.
"""

from docx.document import Document
from docx.section import Section, _Footer, _Header
from docx.text.paragraph import Paragraph


def _set_header_footer_text(container: _Header | _Footer, text: str) -> Paragraph:
    """Unlink a header/footer from previous sections, set its text, and return the paragraph."""
    container.is_linked_to_previous = False
    paragraph: Paragraph
    if len(container.paragraphs) > 0:
        paragraph = container.paragraphs[0]
        paragraph.text = text
        return paragraph
    paragraph = container.add_paragraph(text)
    return paragraph


def set_section_header(section: Section, text: str) -> Paragraph:
    """Unlink and set the primary header text for a section, returning its paragraph."""
    return _set_header_footer_text(section.header, text)


def set_section_footer(section: Section, text: str) -> Paragraph:
    """Unlink and set the primary footer text for a section, returning its paragraph."""
    return _set_header_footer_text(section.footer, text)


def core_set_section_header(
    doc: Document, text: str, section_idx: int = 0, is_primary: bool = True
) -> None:
    """Set the header text for a specific section.

    Args:
        doc: The Word document object.
        text: The text to add to the header.
        section_idx: The index of the section to modify (default is 0 for the first section).
        is_primary: Whether to modify the primary header. Currently only primary is supported via simple API.

    Raises:
        IndexError: If the section index is out of bounds.
    """
    sections = doc.sections
    if section_idx < 0 or section_idx >= len(sections):
        raise IndexError(
            f"Section index {section_idx} is out of bounds. Document has {len(sections)} sections."
        )

    set_section_header(sections[section_idx], text)


def core_set_section_footer(
    doc: Document, text: str, section_idx: int = 0, is_primary: bool = True
) -> None:
    """Set the footer text for a specific section.

    Args:
        doc: The Word document object.
        text: The text to add to the footer.
        section_idx: The index of the section to modify.
        is_primary: Whether to modify the primary footer.

    Raises:
        IndexError: If the section index is out of bounds.
    """
    sections = doc.sections
    if section_idx < 0 or section_idx >= len(sections):
        raise IndexError(
            f"Section index {section_idx} is out of bounds. Document has {len(sections)} sections."
        )

    set_section_footer(sections[section_idx], text)
