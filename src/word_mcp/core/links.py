"""
Link and bookmark operations for Word Document Server.

This module provides functionality for adding hyperlinks (internal and external)
and bookmarks to document paragraphs.
"""

from urllib.parse import urlsplit

from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run

from word_mcp.exception import ValidationError
from word_mcp.validation.domain_validators import validate_non_empty_str


ALLOWED_URL_SCHEMES: tuple[str, ...] = ("http", "https", "mailto")


def validate_hyperlink_url(url: str) -> str:
    """Validate that an external hyperlink uses a safe scheme (http, https, or mailto)."""
    cleaned = url.strip()
    if not cleaned or any(ord(ch) < 32 for ch in cleaned) or "\\" in cleaned:
        raise ValidationError(
            f"Unsupported or unsafe hyperlink URL '{url}'. Only http://, https://, and mailto: URLs are permitted.",
            suggestion="Provide a valid http://, https://, or mailto: URL.",
            details={"param": "url"},
        )
    parsed = urlsplit(cleaned)
    scheme = parsed.scheme.lower()
    if scheme not in ALLOWED_URL_SCHEMES:
        raise ValidationError(
            f"Unsupported hyperlink scheme '{parsed.scheme or 'none'}'. Only http://, https://, and mailto: URLs are permitted.",
            suggestion="Use an http://, https://, or mailto: URL.",
            details={"param": "url"},
        )
    if scheme in ("http", "https") and not parsed.netloc:
        raise ValidationError(
            f"Hyperlink URL '{url}' must include a host.",
            suggestion="Provide a complete URL including host (e.g., https://example.com).",
            details={"param": "url"},
        )
    if scheme == "mailto" and not (parsed.path or parsed.netloc):
        raise ValidationError(
            f"Mailto hyperlink '{url}' must include an address.",
            suggestion="Provide a valid email address (e.g., mailto:user@example.com).",
            details={"param": "url"},
        )
    return cleaned


def core_add_bookmark(doc: Document, paragraph_index: int, name: str) -> None:
    """Add a bookmark to the end of a paragraph.

    Args:
        doc: The Word document object.
        paragraph_index: Index of the paragraph.
        name: The name of the bookmark.
    """
    cleaned_name = validate_non_empty_str(name, "name")
    if paragraph_index < 0 or paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range.")

    paragraph = doc.paragraphs[paragraph_index]

    # Clean the name to be a valid xml id (no spaces)
    name = cleaned_name.replace(" ", "_")

    existing_ids = [
        int(el.get(qn("w:id"), "0"))
        for el in doc.element.xpath(".//w:bookmarkStart")
        if str(el.get(qn("w:id"), "")).isdigit()
    ]
    next_id = str(max(existing_ids, default=-1) + 1)

    # Create the xml elements
    bookmark_start = OxmlElement("w:bookmarkStart")
    bookmark_start.set(qn("w:id"), next_id)
    bookmark_start.set(qn("w:name"), name)

    bookmark_end = OxmlElement("w:bookmarkEnd")
    bookmark_end.set(qn("w:id"), next_id)

    # Append to the paragraph element
    paragraph._p.append(bookmark_start)
    paragraph._p.append(bookmark_end)


def core_add_hyperlink(
    doc: Document,
    paragraph_index: int,
    text: str,
    url: str | None = None,
    bookmark: str | None = None,
) -> None:
    """Add a hyperlink into a paragraph.

    Args:
        doc: The Word document object.
        paragraph_index: Index of the paragraph.
        text: The clickable text of the hyperlink.
        url: The external URL.
        bookmark: The internal bookmark name to link to.
    """
    cleaned_text = validate_non_empty_str(text, "text")
    if (url is not None) == (bookmark is not None):
        raise ValidationError(
            "Must provide exactly one of 'url' or 'bookmark'.",
            suggestion="Provide either 'url' for an external link or 'bookmark' for an internal link, not both.",
        )

    safe_url: str | None = None
    bookmark_cleaned: str | None = None
    if url is not None:
        safe_url = validate_hyperlink_url(url)
    elif bookmark is not None:
        bookmark_cleaned = validate_non_empty_str(bookmark, "bookmark").replace(
            " ", "_"
        )

    if paragraph_index < 0 or paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range.")

    paragraph = doc.paragraphs[paragraph_index]

    # Create the w:hyperlink tag
    hyperlink = OxmlElement("w:hyperlink")

    if safe_url is not None:
        part = paragraph.part
        r_id = part.relate_to(safe_url, RT.HYPERLINK, is_external=True)
        hyperlink.set(qn("r:id"), r_id)
    elif bookmark_cleaned is not None:
        # Link to internal bookmark
        hyperlink.set(qn("w:anchor"), bookmark_cleaned)

    # Create a new run with the text
    new_run = Run(OxmlElement("w:r"), paragraph)
    new_run.text = cleaned_text

    # Optional: styling
    new_run.font.color.rgb = None
    new_run.font.color.theme_color = 10  # Hyperlink theme color typically
    new_run.font.underline = True

    # Append the run xml to the hyperlink xml
    hyperlink.append(new_run._r)

    # Append the hyperlink to the paragraph xml
    paragraph._p.append(hyperlink)
