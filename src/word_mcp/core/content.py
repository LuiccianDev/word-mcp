"""Content-related core operations for Word Document Server.

This module provides functions to manipulate various types of content
in Word documents, including headings, paragraphs, and images.
"""

import os
from typing import Any

from docx.document import Document as DocumentType
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.text.paragraph import Paragraph

from word_mcp.core.styles import ensure_heading_style
from word_mcp.exception import ValidationError
from word_mcp.utils.document_utils import iter_unique_table_cells
from word_mcp.validation.document_validators import validate_image_header


def validate_heading_level(level: Any, param_name: str = "level") -> int:
    """Validate that a heading/TOC level is an integer between 1 and 9."""
    if isinstance(level, bool):
        raise ValidationError(
            f"Invalid {param_name}: {level!r}. Must be an integer between 1 and 9."
        )
    try:
        level_int = int(level)
    except (ValueError, TypeError) as error:
        raise ValidationError(
            f"Invalid {param_name}: {level!r}. Must be an integer between 1 and 9."
        ) from error
    if isinstance(level, float) and not level.is_integer():
        raise ValidationError(
            f"Invalid {param_name}: {level!r}. Must be an integer between 1 and 9."
        )
    if not 1 <= level_int <= 9:
        raise ValidationError(
            f"Invalid {param_name}: {level_int}. Must be an integer between 1 and 9."
        )
    return level_int


def _validate_paragraph_style(doc: DocumentType, style: Any) -> str:
    """Validate that a paragraph style exists in the document and is a paragraph style."""
    if not isinstance(style, str) or style not in doc.styles:
        raise ValidationError(
            f"Paragraph style '{style}' does not exist in the document. "
            "Specify an existing paragraph style such as 'Normal'."
        )
    if doc.styles[style].type != WD_STYLE_TYPE.PARAGRAPH:
        raise ValidationError(
            f"Style '{style}' has type {doc.styles[style].type.name}, expected PARAGRAPH."
        )
    return style


def core_add_heading(doc: DocumentType, text: str, level: int = 1) -> dict[str, Any]:
    """Add a heading to a Word document.

    Args:
        doc: The document object.
        text: The text content of the heading.
        level: The heading level (1-9).

    Returns:
        dict: Details of the added heading.
    """
    try:
        ensure_heading_style(doc, level=level, overwrite_existing=False)
        doc.add_heading(text, level=level)
        return {"heading_text": text, "heading_level": level}
    except (KeyError, AttributeError):
        # Fallback for missing styles
        paragraph = doc.add_paragraph(text)
        paragraph.style = doc.styles["Normal"]
        run = paragraph.runs[0]
        run.bold = True
        font_sizes = {1: 16, 2: 14}
        run.font.size = Pt(font_sizes.get(level, 12))
        return {"heading_text": text, "heading_level": level, "fallback_applied": True}


def core_add_paragraph(
    doc: DocumentType, text: str, style: str | None = None
) -> dict[str, Any]:
    """Add a paragraph to a Word document.

    Args:
        doc: The document object.
        text: The text content.
        style: Optional style name.

    Returns:
        dict: Details of the added paragraph.
    """
    style_applied = "Normal"
    if style is not None:
        style_applied = _validate_paragraph_style(doc, style)

    paragraph = doc.add_paragraph(text)
    if style is not None:
        paragraph.style = doc.styles[style_applied]

    return {"paragraph_text": text, "style_applied": style_applied}


def core_add_picture(
    doc: DocumentType, image_path: str, width: float | None = None
) -> dict[str, Any]:
    """Add an image to a Word document.

    Args:
        doc: The document object.
        image_path: Absolute path to the image file.
        width: Optional width in inches.

    Returns:
        dict: Details of the added picture.
    """
    validate_image_header(image_path)

    if width is not None:
        doc.add_picture(image_path, width=Inches(width))
    else:
        doc.add_picture(image_path)

    return {
        "image_name": os.path.basename(image_path),
        "image_path": image_path,
        "width_inches": width,
    }


def core_add_page_break(doc: DocumentType) -> None:
    """Add a page break to the document."""
    doc.add_page_break()


def validate_paragraph_index(doc: DocumentType, paragraph_index: int) -> Paragraph:
    """Validate paragraph_index against doc.paragraphs and return the Paragraph.

    Raises:
        IndexError: If the document has no paragraphs or paragraph_index is out of range.
    """
    paragraphs = doc.paragraphs
    total_paragraphs = len(paragraphs)
    if total_paragraphs == 0:
        raise IndexError("Document contains no paragraphs")
    if paragraph_index < 0 or paragraph_index >= total_paragraphs:
        raise IndexError(
            f"Paragraph index {paragraph_index} is out of range (0-{total_paragraphs - 1})"
        )
    return paragraphs[paragraph_index]


def core_delete_paragraph(doc: DocumentType, paragraph_index: int) -> None:
    """Delete a paragraph from a document."""
    paragraph = validate_paragraph_index(doc, paragraph_index)
    paragraph_element = paragraph._p
    paragraph_element.getparent().remove(paragraph_element)


def core_add_table_of_contents(
    doc: DocumentType,
    title: str = "Table of Contents",
    max_level: int = 3,
    page_break: bool = True,
) -> dict[str, Any]:
    """Add a Table of Contents to the document and mark fields for auto-update.

    Args:
        doc: The document object.
        title: Title of the TOC.
        max_level: Maximum heading level to include (1-9).
        page_break: Whether to insert a page break after the TOC field.

    Returns:
        dict: Details of the added TOC.
    """
    validated_level = validate_heading_level(max_level, param_name="max_level")
    paragraph = doc.add_paragraph()
    try:
        paragraph.style = doc.styles["TOC Heading"]
    except KeyError:
        pass
    run = paragraph.add_run(title)
    run.bold = True
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    paragraph = doc.add_paragraph()
    run = paragraph.add_run()

    # Create the TOC fields with w:dirty="true" so Word updates on open
    fldChar = OxmlElement("w:fldChar")  # noqa: N806
    fldChar.set(qn("w:fldCharType"), "begin")
    fldChar.set(qn("w:dirty"), "true")

    instrText = OxmlElement("w:instrText")  # noqa: N806
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f'TOC \\o "1-{validated_level}" \\h \\z \\u'

    fldChar2 = OxmlElement("w:fldChar")  # noqa: N806
    fldChar2.set(qn("w:fldCharType"), "separate")

    fldChar3 = OxmlElement("w:fldChar")  # noqa: N806
    fldChar3.set(qn("w:fldCharType"), "end")

    run._r.append(fldChar)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

    # Ensure Word updates TOC and other fields automatically on open
    settings_el = doc.settings.element
    if settings_el.find(qn("w:updateFields")) is None:
        update_fields = OxmlElement("w:updateFields")
        update_fields.set(qn("w:val"), "true")
        settings_el.append(update_fields)

    if page_break:
        doc.add_page_break()

    return {
        "title": title,
        "max_level": validated_level,
        "message": "Table of Contents field added with automatic field update enabled.",
    }


def _is_plain_text_run(run_el: Any) -> bool:
    """Return True if <w:r> contains no inline drawings, pictures, or breaks."""
    return (
        run_el.find(qn("w:drawing")) is None
        and run_el.find(qn("w:pict")) is None
        and run_el.find(qn("w:br")) is None
    )


def _replace_in_paragraph(paragraph: Paragraph, old_text: str, new_text: str) -> int:
    """Replace all occurrences of old_text in paragraph, including cross-run matches."""
    run_text = "".join(r.text for r in paragraph.runs)
    total_hits = run_text.count(old_text)
    if total_hits == 0:
        return 0

    intra_run_hits = sum(run.text.count(old_text) for run in paragraph.runs)
    if intra_run_hits == total_hits:
        for run in paragraph.runs:
            if old_text in run.text:
                run.text = run.text.replace(old_text, new_text)
        return total_hits

    plain_runs = [r for r in paragraph.runs if _is_plain_text_run(r._r)]
    if plain_runs:
        plain_text = "".join(r.text for r in plain_runs)
        if old_text in plain_text:
            plain_hits = plain_text.count(old_text)
            plain_runs[0].text = plain_text.replace(old_text, new_text)
            for extra_run in plain_runs[1:]:
                paragraph._p.remove(extra_run._r)
            return plain_hits

    return 0


def _replace_in_container(container: Any, old_text: str, new_text: str) -> int:
    """Replace text across all paragraphs and nested tables in a container."""
    count = 0
    for paragraph in container.paragraphs:
        count += _replace_in_paragraph(paragraph, old_text, new_text)
    for table in container.tables:
        for _, _, cell in iter_unique_table_cells(table):
            count += _replace_in_container(cell, old_text, new_text)
    return count


def core_find_and_replace_text(doc: DocumentType, old_text: str, new_text: str) -> int:
    """Find and replace text throughout paragraphs, tables, headers, and footers."""
    if not old_text:
        raise ValueError("Search text cannot be empty")

    replacement_count = _replace_in_container(doc, old_text, new_text)
    seen_hf: set[int] = set()
    for section in doc.sections:
        for header_or_footer in (section.header, section.footer):
            if getattr(header_or_footer, "is_linked_to_previous", False):
                continue
            hf_id = id(header_or_footer._element)
            if hf_id in seen_hf:
                continue
            seen_hf.add(hf_id)
            replacement_count += _replace_in_container(
                header_or_footer, old_text, new_text
            )

    return replacement_count


_BATCH_EDIT_REQUIRED_KEYS: dict[str, tuple[str, ...]] = {
    "replace_text": ("old_text", "new_text"),
    "replace_paragraph": ("paragraph_index", "text"),
    "delete_paragraph": ("paragraph_index",),
    "insert_after_paragraph": ("paragraph_index", "text"),
}


def core_batch_edit(
    doc: DocumentType, operations: list[dict[str, Any]]
) -> dict[str, Any]:
    """Validate and apply multiple edit operations sequentially in one pass.

    Operations execute in order against live ``doc.paragraphs`` indices.
    """
    if not isinstance(operations, list) or not operations:
        raise ValueError("operations must be a non-empty list of edit dictionaries")

    for idx, entry in enumerate(operations):
        if not isinstance(entry, dict):
            raise ValueError(f"Operation at index {idx} must be a dict")
        op_name = entry.get("op")
        if not isinstance(op_name, str) or op_name not in _BATCH_EDIT_REQUIRED_KEYS:
            valid = ", ".join(sorted(_BATCH_EDIT_REQUIRED_KEYS))
            raise ValueError(
                f"Unknown batch_edit op '{op_name}' at index {idx}. Valid: {valid}"
            )
        missing = [k for k in _BATCH_EDIT_REQUIRED_KEYS[op_name] if k not in entry]
        if missing:
            raise ValueError(
                f"Operation '{op_name}' at index {idx} missing required keys: {missing}"
            )
        if "paragraph_index" in _BATCH_EDIT_REQUIRED_KEYS[op_name]:
            p_idx = entry["paragraph_index"]
            if isinstance(p_idx, bool) or not isinstance(p_idx, int):
                raise ValueError(
                    f"Operation '{op_name}' at index {idx} requires an integer paragraph_index"
                )
        if op_name == "replace_text" and not entry["old_text"]:
            raise ValueError(
                f"Operation 'replace_text' at index {idx} requires non-empty old_text"
            )
        if op_name == "insert_after_paragraph" and entry.get("style") is not None:
            _validate_paragraph_style(doc, entry["style"])

    paragraphs = doc.paragraphs
    details: list[dict[str, Any]] = []
    for entry in operations:
        op_name = entry["op"]
        if op_name == "replace_text":
            count = core_find_and_replace_text(
                doc, str(entry["old_text"]), str(entry["new_text"])
            )
            details.append({"op": op_name, "replacements": count})
        elif op_name == "replace_paragraph":
            p_idx = entry["paragraph_index"]
            total = len(paragraphs)
            if total == 0:
                raise IndexError("Document contains no paragraphs")
            if p_idx < 0 or p_idx >= total:
                raise IndexError(
                    f"Paragraph index {p_idx} is out of range (0-{total - 1})"
                )
            paragraphs[p_idx].text = str(entry["text"])
            details.append({"op": op_name, "paragraph_index": p_idx})
        elif op_name == "delete_paragraph":
            p_idx = entry["paragraph_index"]
            total = len(paragraphs)
            if total == 0:
                raise IndexError("Document contains no paragraphs")
            if p_idx < 0 or p_idx >= total:
                raise IndexError(
                    f"Paragraph index {p_idx} is out of range (0-{total - 1})"
                )
            paragraph_element = paragraphs[p_idx]._p
            paragraph_element.getparent().remove(paragraph_element)
            del paragraphs[p_idx]
            details.append({"op": op_name, "paragraph_index": p_idx})
        elif op_name == "insert_after_paragraph":
            p_idx = entry["paragraph_index"]
            total = len(paragraphs)
            if total == 0:
                raise IndexError("Document contains no paragraphs")
            if p_idx < 0 or p_idx >= total:
                raise IndexError(
                    f"Paragraph index {p_idx} is out of range (0-{total - 1})"
                )
            target_para = paragraphs[p_idx]
            new_p = OxmlElement("w:p")
            target_para._p.addnext(new_p)
            inserted = Paragraph(new_p, target_para._parent)
            inserted.text = str(entry["text"])
            if entry.get("style") is not None:
                inserted.style = doc.styles[str(entry["style"])]
            paragraphs.insert(p_idx + 1, inserted)
            details.append({"op": op_name, "paragraph_index": p_idx})

    return {"applied_count": len(details), "operations": details}
