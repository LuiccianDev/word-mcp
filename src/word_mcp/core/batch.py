"""Batch and composite document building operations for Word MCP.

This module provides high-efficiency in-memory document building, allowing
full documents with typography, margins, line spacing, headers, footers,
tables, lists, and headings to be generated in a single pass.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from typing import Any

from docx.document import Document as DocumentType
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.text.run import Run

from word_mcp.core.content import core_add_table_of_contents, validate_heading_level
from word_mcp.core.links import validate_hyperlink_url
from word_mcp.core.presets import (
    apply_profile_typography,
    resolve_page_size,
    resolve_profile,
)
from word_mcp.core.tables import validate_table_dimensions
from word_mcp.exception import ValidationError
from word_mcp.validation.document_validators import (
    PathAccess,
    validate_image_header,
    validate_path,
)


logger = logging.getLogger(__name__)


MAX_BATCH_ELEMENTS = 5_000
MAX_BATCH_ITEMS = 5_000
MAX_BATCH_TABLE_CELLS = 50_000
MAX_BATCH_IMAGE_BYTES = 50 * 1024 * 1024
MAX_LIST_DEPTH = 10
VALID_MARGIN_KEYS = frozenset({"top", "bottom", "left", "right"})


def validate_margins(margins: Any) -> None:
    """Validate margin dictionary keys and numeric values."""
    if margins is None:
        return
    if not isinstance(margins, dict):
        allowed = ", ".join(sorted(VALID_MARGIN_KEYS))
        raise ValidationError(
            f"Invalid margins: expected a dict with keys from ({allowed})."
        )
    unknown_keys = sorted(k for k in margins if k not in VALID_MARGIN_KEYS)
    if unknown_keys:
        allowed = ", ".join(sorted(VALID_MARGIN_KEYS))
        unknown_str = ", ".join(repr(k) for k in unknown_keys)
        raise ValidationError(
            f"Unknown margin key(s): {unknown_str}. Allowed keys: {allowed}."
        )
    for key, value in margins.items():
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValidationError(
                f"Invalid margin value for '{key}': {value!r}. Must be a non-negative number."
            )
        if value < 0:
            raise ValidationError(
                f"Invalid margin value for '{key}': {value}. Must be non-negative."
            )


def _normalize_alignment(align: Any, context: str = "alignment") -> WD_ALIGN_PARAGRAPH:
    """Normalize and validate paragraph/image alignment against ALIGNMENT_MAP."""
    if not isinstance(align, str):
        allowed = ", ".join(sorted(ALIGNMENT_MAP))
        raise ValidationError(
            f"Invalid {context} {align!r}. Allowed values: {allowed}."
        )
    normalized = align.strip().lower()
    if normalized not in ALIGNMENT_MAP:
        allowed = ", ".join(sorted(ALIGNMENT_MAP))
        raise ValidationError(
            f"Invalid {context} '{align}'. Allowed values: {allowed}."
        )
    return ALIGNMENT_MAP[normalized]


def _validate_table_style(doc: DocumentType, style: Any, prefix: str = "") -> str:
    """Validate that a table style exists in doc.styles and has TABLE type."""
    if not isinstance(style, str) or style not in doc.styles:
        raise ValidationError(
            f"{prefix}Table style '{style}' does not exist in the document. "
            "Use an existing table style such as 'Table Grid'."
        )
    if doc.styles[style].type != WD_STYLE_TYPE.TABLE:
        raise ValidationError(
            f"{prefix}Style '{style}' has type {doc.styles[style].type.name}, expected TABLE."
        )
    return style


def validate_element(doc: DocumentType, elem: Any, index: int | None = None) -> None:
    """Validate a single batch element before mutating the document."""
    prefix = f"Element at index {index}: " if index is not None else ""
    if not isinstance(elem, dict):
        raise ValidationError(f"{prefix}Element must be a dictionary.")

    raw_type = elem.get("type", "paragraph")
    if not isinstance(raw_type, str):
        valid = ", ".join(SUPPORTED_ELEMENT_TYPES)
        raise ValidationError(
            f"{prefix}Invalid element type {raw_type!r}. Supported element types: {valid}."
        )
    elem_type = raw_type.lower()

    if elem_type == "heading":
        validate_heading_level(elem.get("level", 1), param_name=f"{prefix}level")
        if elem.get("alignment") is not None:
            _normalize_alignment(elem["alignment"], context=f"{prefix}alignment")
        return

    if elem_type == "paragraph":
        if elem.get("alignment") is not None:
            _normalize_alignment(elem["alignment"], context=f"{prefix}alignment")
        return

    if elem_type == "table":
        headers = elem.get("headers", [])
        rows_data = elem.get("rows", [])
        total_rows = len(rows_data) + (1 if headers else 0)
        total_cols = (
            len(headers) if headers else (len(rows_data[0]) if rows_data else 1)
        )
        validate_table_dimensions(total_rows, total_cols)
        style = elem.get("style", "Table Grid")
        if style is not None:
            _validate_table_style(doc, style, prefix=prefix)
        return

    if elem_type in (
        "bullet_list",
        "bullet",
        "list",
        "numbered_list",
        "number_list",
        "page_break",
        "title_block",
    ):
        return

    if elem_type in ("callout", "quote"):
        raw_variant = elem.get("variant") or elem.get("alert_type")
        if raw_variant is not None:
            variant_key = str(raw_variant).strip().lower()
            if variant_key not in CALLOUT_VARIANTS:
                valid = ", ".join(sorted(CALLOUT_VARIANTS))
                raise ValidationError(
                    f"{prefix}Unsupported callout variant '{raw_variant}'. Valid variants: {valid}."
                )
        return

    if elem_type in ("image", "picture"):
        raw_path = elem.get("path") or elem.get("image_path")
        validate_path(raw_path, PathAccess.SANDBOX_FILE_READ, param_name="image.path")
        width = elem.get("width")
        if width is not None and float(width) <= 0:
            raise ValidationError(f"{prefix}Image width must be positive, got {width}")
        if elem.get("alignment") is not None:
            _normalize_alignment(elem["alignment"], context=f"{prefix}alignment")
        return

    if elem_type == "toc":
        validate_heading_level(
            elem.get("max_level", 3), param_name=f"{prefix}max_level"
        )
        return

    if elem_type in ("references", "bibliography"):
        if elem.get("include_heading", True):
            validate_heading_level(elem.get("level", 1), param_name=f"{prefix}level")
        return

    valid = ", ".join(SUPPORTED_ELEMENT_TYPES)
    raise ValidationError(
        f"{prefix}Unknown element type '{elem_type}'. Supported element types: {valid}."
    )


def _element_validation_error(
    message: str,
    *,
    index: int | None = None,
    element_type: str | None = None,
    field: str | None = None,
) -> ValidationError:
    """Build a ValidationError carrying element index, type, and field diagnostics."""
    parts = [f"Element at index {index}" if index is not None else "Element"]
    if element_type is not None:
        parts.append(f"(type={element_type!r})")
    if field is not None:
        parts.append(f"field '{field}'")
    details: dict[str, Any] = {}
    if index is not None:
        details["element_index"] = index
    if element_type is not None:
        details["element_type"] = element_type
    if field is not None:
        details["field"] = field
    return ValidationError(f"{' '.join(parts)}: {message}", details=details or None)


def _require_str_field(
    elem: dict[str, Any],
    field: str,
    default: str = "",
    *,
    index: int | None,
    element_type: str,
) -> str:
    value = elem.get(field, default)
    if not isinstance(value, str):
        raise _element_validation_error(
            f"must be a string, got {type(value).__name__}.",
            index=index,
            element_type=element_type,
            field=field,
        )
    return value


def _require_int_field(
    elem: dict[str, Any],
    field: str,
    default: int,
    *,
    index: int | None,
    element_type: str,
) -> int:
    value = elem.get(field, default)
    if isinstance(value, bool):
        raise _element_validation_error(
            "must be an integer, got bool.",
            index=index,
            element_type=element_type,
            field=field,
        )
    try:
        return int(value)
    except (TypeError, ValueError) as exc:
        raise _element_validation_error(
            f"must be an integer, got {value!r} ({type(value).__name__}).",
            index=index,
            element_type=element_type,
            field=field,
        ) from exc


def _require_float_field(
    elem: dict[str, Any],
    field: str,
    default: float | None = None,
    *,
    index: int | None,
    element_type: str,
) -> float:
    value = elem.get(field, default)
    if value is None or isinstance(value, bool):
        raise _element_validation_error(
            f"must be a number, got {type(value).__name__}.",
            index=index,
            element_type=element_type,
            field=field,
        )
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise _element_validation_error(
            f"must be a number, got {value!r} ({type(value).__name__}).",
            index=index,
            element_type=element_type,
            field=field,
        ) from exc


def _resolve_alignment_field(
    elem: dict[str, Any],
    *,
    index: int | None,
    element_type: str,
) -> Any:
    align = elem.get("alignment")
    if align is None:
        return None
    if not isinstance(align, str):
        raise _element_validation_error(
            f"must be a string, got {type(align).__name__}.",
            index=index,
            element_type=element_type,
            field="alignment",
        )
    return ALIGNMENT_MAP.get(align.lower())


@dataclass
class _BatchBudget:
    """Tracks aggregate resource usage across a single batch render."""

    items: int = 0
    table_cells: int = 0
    image_bytes: int = 0

    def add_items(self, count: int = 1) -> None:
        self.items += count
        if self.items > MAX_BATCH_ITEMS:
            raise ValueError(
                f"Batch rendered items count ({self.items}) exceeds maximum limit ({MAX_BATCH_ITEMS})."
            )

    def add_table_cells(self, cells: int) -> None:
        self.table_cells += cells
        if self.table_cells > MAX_BATCH_TABLE_CELLS:
            raise ValueError(
                f"Batch total table cells ({self.table_cells}) exceeds maximum limit ({MAX_BATCH_TABLE_CELLS})."
            )

    def add_image_bytes(self, size_bytes: int) -> None:
        self.image_bytes += size_bytes
        if self.image_bytes > MAX_BATCH_IMAGE_BYTES:
            raise ValueError(
                f"Batch total embedded image bytes ({self.image_bytes}) exceeds maximum limit ({MAX_BATCH_IMAGE_BYTES})."
            )


def validate_batch_elements(elements: list[dict[str, Any]] | None) -> None:
    """Enforce bounded batch element count."""
    if elements is not None and not isinstance(elements, list):
        raise ValidationError(
            f"Parameter 'elements' must be a list of element dictionaries, got {type(elements).__name__}.",
            details={"field": "elements"},
        )
    if elements is not None and len(elements) > MAX_BATCH_ELEMENTS:
        raise ValueError(
            f"Batch elements count ({len(elements)}) exceeds maximum limit ({MAX_BATCH_ELEMENTS})."
        )


def render_elements_batch(
    doc: DocumentType, elements: list[dict[str, Any]] | None
) -> tuple[dict[str, int], int, str]:
    """Validate and render a list of elements into doc, returning (counts, total, summary)."""
    validate_batch_elements(elements)
    if elements:
        for idx, elem in enumerate(elements):
            validate_element(doc, elem, index=idx)
    counts: dict[str, int] = {}
    budget = _BatchBudget()
    if elements:
        for idx, elem in enumerate(elements):
            if not isinstance(elem, dict):
                raise _element_validation_error(
                    f"must be a dictionary, got {type(elem).__name__}.",
                    index=idx,
                )
            try:
                t = render_element(doc, elem, budget=budget, index=idx)
            except ValidationError:
                raise
            except (TypeError, ValueError, AttributeError) as exc:
                raw_type = elem.get("type", "paragraph")
                type_label = (
                    raw_type.strip().lower()
                    if isinstance(raw_type, str)
                    else type(raw_type).__name__
                )
                raise _element_validation_error(
                    str(exc).strip() or type(exc).__name__,
                    index=idx,
                    element_type=type_label,
                ) from exc
            counts[t] = counts.get(t, 0) + 1
    total = sum(counts.values())
    summary = ", ".join(f"{v} {k}s" for k, v in counts.items())
    return counts, total, summary


ALIGNMENT_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

SUPPORTED_ELEMENT_TYPES = (
    "heading",
    "paragraph",
    "table",
    "bullet_list",
    "numbered_list",
    "page_break",
    "callout",
    "image",
    "toc",
    "references",
    "title_block",
)


@dataclass(frozen=True)
class CalloutStyle:
    """Visual configuration for a styled alert callout box."""

    label: str
    accent_hex: str
    fill_hex: str
    title_hex: str


CALLOUT_VARIANTS: dict[str, CalloutStyle] = {
    "note": CalloutStyle("Note", "0969DA", "F0F6FC", "0550AE"),
    "tip": CalloutStyle("Tip", "1A7F37", "F0FDF4", "116329"),
    "important": CalloutStyle("Important", "8250DF", "F5F0FF", "6639BA"),
    "warning": CalloutStyle("Warning", "9A6700", "FFF8C5", "7D4E00"),
    "caution": CalloutStyle("Caution", "CF222E", "FFEBE9", "A40E26"),
}

_ALERT_MARKER_RE = re.compile(
    r"^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(.*)$",
    re.IGNORECASE,
)


def _render_callout_box(
    doc: DocumentType,
    text: str,
    style: CalloutStyle,
    title: str | None = None,
) -> None:
    table = doc.add_table(rows=1, cols=1)
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is not None:
        tbl_pr.remove(tbl_w)
    tbl_pr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="5000" w:type="pct"/>'))

    cell = table.cell(0, 0)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_pr.append(
        parse_xml(
            f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{style.fill_hex}"/>'
        )
    )
    tc_pr.append(
        parse_xml(
            f"<w:tcBorders {nsdecls('w')}>"
            f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{style.accent_hex}"/>'
            f'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f"</w:tcBorders>"
        )
    )
    tc_pr.append(
        parse_xml(
            f"<w:tcMar {nsdecls('w')}>"
            f'  <w:top w:w="120" w:type="dxa"/>'
            f'  <w:left w:w="200" w:type="dxa"/>'
            f'  <w:bottom w:w="120" w:type="dxa"/>'
            f'  <w:right w:w="160" w:type="dxa"/>'
            f"</w:tcMar>"
        )
    )

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)

    header_label = str(title).strip() if title else style.label.upper()
    title_run = p.add_run(header_label)
    title_run.bold = True
    title_run.font.color.rgb = RGBColor.from_string(style.title_hex)

    if text:
        title_run.add_break()
        add_inline_formatted_text(p, text)


def apply_page_number_field(paragraph: Any) -> None:
    """Add a native Word PAGE field to a paragraph."""
    run = paragraph.add_run(" ")
    fld_simple = OxmlElement("w:fldSimple")
    fld_simple.set(qn("w:instr"), "PAGE")
    run._r.append(fld_simple)


def apply_document_settings(
    doc: DocumentType,
    font_name: str | None = None,
    font_size: float | None = None,
    line_spacing: float | None = None,
    space_after: float | None = None,
    margins: dict[str, float] | None = None,
    orientation: str | None = None,
    header_text: str | None = None,
    footer_text: str | None = None,
    page_numbers: bool = False,
    preset: str | None = None,
    page_size: str | None = None,
) -> dict[str, Any]:
    """Configure document-wide styles, page setup, header, and footer."""
    validate_margins(margins)
    config = resolve_profile(preset)

    if font_name is not None:
        config["font_name"] = font_name
    if font_size is not None:
        config["font_size"] = font_size
    if line_spacing is not None:
        config["line_spacing"] = line_spacing
    if space_after is not None:
        config["space_after"] = space_after
    if margins is not None:
        config["margins"] = margins
    if page_size is not None:
        config["page_size"] = page_size

    if orientation is not None and orientation.lower() not in ("portrait", "landscape"):
        raise ValueError("Orientation must be 'portrait' or 'landscape'")

    width, height = resolve_page_size(str(config.get("page_size", "letter")))
    validate_margins(config.get("margins"))
    apply_profile_typography(doc, config)

    # Configure sections (page size, margins, orientation, headers/footers)
    for section in doc.sections:
        orient = (orientation or "portrait").lower()
        if orient == "landscape":
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = max(width, height)
            section.page_height = min(width, height)
        else:
            section.orientation = WD_ORIENT.PORTRAIT
            section.page_width = min(width, height)
            section.page_height = max(width, height)

        m = config.get("margins", {})
        if "top" in m:
            section.top_margin = Cm(float(m["top"]))
        if "bottom" in m:
            section.bottom_margin = Cm(float(m["bottom"]))
        if "left" in m:
            section.left_margin = Cm(float(m["left"]))
        if "right" in m:
            section.right_margin = Cm(float(m["right"]))

        if header_text:
            header_para = section.header.paragraphs[0]
            header_para.text = header_text
            header_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if len(header_para.runs) > 0:
                header_para.runs[0].font.size = Pt(8.5)
                header_para.runs[0].font.color.rgb = RGBColor(128, 128, 128)

        if footer_text or page_numbers:
            footer_para = section.footer.paragraphs[0]
            footer_para.text = footer_text or ""
            footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if page_numbers:
                if footer_text:
                    footer_para.add_run(" | Page ")
                apply_page_number_field(footer_para)
            if len(footer_para.runs) > 0:
                footer_para.runs[0].font.size = Pt(8.5)
                footer_para.runs[0].font.color.rgb = RGBColor(128, 128, 128)

    return config


_INLINE_LINK_RE = re.compile(r"^\[([^\[\]]+)\]\(([^\s()]+)\)$")


def _append_inline_hyperlink(paragraph: Any, label: str, target: str) -> bool:
    """Append an external or bookmark w:hyperlink to paragraph; return False if invalid."""
    hyperlink = OxmlElement("w:hyperlink")
    if target.startswith("#") and len(target) > 1:
        hyperlink.set(qn("w:anchor"), target[1:].replace(" ", "_"))
    else:
        try:
            safe_target = validate_hyperlink_url(target)
        except ValueError:
            return False
        r_id = paragraph.part.relate_to(safe_target, RT.HYPERLINK, is_external=True)
        hyperlink.set(qn("r:id"), r_id)

    run = Run(OxmlElement("w:r"), paragraph)
    run.text = label
    run.font.color.theme_color = 10
    run.font.underline = True
    hyperlink.append(run._r)
    paragraph._p.append(hyperlink)
    return True


def add_inline_formatted_text(paragraph: Any, text: str) -> None:
    """Parse inline [label](url), **bold**, and *italic* markdown in paragraph text."""
    tokens = re.split(r"(\[[^\[\]]+\]\([^\s()]+\)|\*\*.*?\*\*|\*.*?\*)", text)
    for token in tokens:
        if not token:
            continue
        link_match = _INLINE_LINK_RE.match(token)
        if link_match and _append_inline_hyperlink(
            paragraph, link_match.group(1), link_match.group(2)
        ):
            continue
        if token.startswith("**") and token.endswith("**") and len(token) >= 4:
            run = paragraph.add_run(token[2:-2])
            run.bold = True
        elif token.startswith("*") and token.endswith("*") and len(token) >= 2:
            run = paragraph.add_run(token[1:-1])
            run.italic = True
        else:
            paragraph.add_run(token)


def _render_list_items(
    doc: DocumentType,
    items: Any,
    style_name: str,
    base_level: int = 0,
    *,
    _depth: int = 0,
    budget: _BatchBudget | None = None,
) -> None:
    """Render flat or nested list items with dynamic indentation."""
    if _depth > MAX_LIST_DEPTH:
        raise ValueError(
            f"List nesting depth ({_depth}) exceeds maximum limit ({MAX_LIST_DEPTH})."
        )
    if isinstance(items, str):
        items = [items]
    for item in items:
        if isinstance(item, dict):
            text = str(item.get("text", ""))
            level = int(item.get("level", base_level))
            if level < 0 or level > MAX_LIST_DEPTH:
                raise ValueError(
                    f"List item level ({level}) must be between 0 and {MAX_LIST_DEPTH}."
                )
            if budget is not None:
                budget.add_items(1)
            p = doc.add_paragraph(style=style_name)
            if level > 0:
                p.paragraph_format.left_indent = Cm(0.63 * level)
            add_inline_formatted_text(p, text)
            children = item.get("children")
            if children:
                _render_list_items(
                    doc,
                    children,
                    style_name,
                    base_level=min(level + 1, MAX_LIST_DEPTH),
                    _depth=_depth + 1,
                    budget=budget,
                )
        elif isinstance(item, list):
            _render_list_items(
                doc,
                item,
                style_name,
                base_level=min(base_level + 1, MAX_LIST_DEPTH),
                _depth=_depth + 1,
                budget=budget,
            )
        else:
            if budget is not None:
                budget.add_items(1)
            p = doc.add_paragraph(style=style_name)
            if base_level > 0:
                p.paragraph_format.left_indent = Cm(0.63 * base_level)
            add_inline_formatted_text(p, str(item))


def _format_apa_reference(entry: str | dict[str, Any]) -> str:
    """Format a plain string or structured citation dictionary in APA 7 style."""
    if isinstance(entry, str):
        return entry
    parts: list[str] = []
    authors = str(entry.get("authors", "")).strip()
    year = str(entry.get("year", "")).strip()
    title = str(entry.get("title", "")).strip()
    source = str(entry.get("source", "")).strip()
    doi = str(entry.get("doi") or entry.get("url") or "").strip()

    if authors:
        parts.append(authors if authors.endswith(".") else f"{authors}.")
    if year:
        parts.append(f"({year}).")
    if title:
        parts.append(f"*{title}*." if not title.endswith(".") else f"*{title}*")
    if source:
        parts.append(source if source.endswith(".") else f"{source}.")
    if doi:
        parts.append(doi)
    return " ".join(parts)


def render_element(
    doc: DocumentType,
    elem: dict[str, Any],
    budget: _BatchBudget | None = None,
    *,
    index: int | None = None,
) -> str:
    """Render a single content element dictionary into the docx Document.

    Returns:
        Type of rendered element.
    """
    active_budget = budget if budget is not None else _BatchBudget()
    if not isinstance(elem, dict):
        raise _element_validation_error(
            f"must be a dictionary, got {type(elem).__name__}.",
            index=index,
        )

    raw_type = elem.get("type", "paragraph")
    if not isinstance(raw_type, str) or not raw_type.strip():
        raise _element_validation_error(
            f"must be a non-empty string, got {raw_type!r} ({type(raw_type).__name__}).",
            index=index,
            field="type",
        )
    elem_type = raw_type.strip().lower()

    if elem_type == "heading":
        level = validate_heading_level(elem.get("level", 1), param_name="level")
        align = elem.get("alignment")
        resolved_align = (
            _normalize_alignment(align, context="alignment")
            if align is not None
            else None
        )
        text = _require_str_field(elem, "text", "", index=index, element_type=elem_type)
        p = doc.add_heading(text, level=level)
        if resolved_align is not None:
            p.alignment = resolved_align
        return "heading"

    elif elem_type == "paragraph":
        align = elem.get("alignment")
        resolved_align = (
            _normalize_alignment(align, context="alignment")
            if align is not None
            else None
        )
        text = _require_str_field(elem, "text", "", index=index, element_type=elem_type)
        p = doc.add_paragraph()
        add_inline_formatted_text(p, text)

        if resolved_align is not None:
            p.alignment = resolved_align

        if "space_after" in elem and elem["space_after"] is not None:
            space_after = _require_float_field(
                elem, "space_after", index=index, element_type=elem_type
            )
            p.paragraph_format.space_after = Pt(space_after)
        if "line_spacing" in elem and elem["line_spacing"] is not None:
            line_spacing = _require_float_field(
                elem, "line_spacing", index=index, element_type=elem_type
            )
            p.paragraph_format.line_spacing = line_spacing
        if elem.get("bold"):
            for run in p.runs:
                run.bold = True
        if elem.get("italic"):
            for run in p.runs:
                run.italic = True
        return "paragraph"

    elif elem_type == "table":
        raw_headers = elem.get("headers")
        if raw_headers is not None and not isinstance(raw_headers, list):
            raise _element_validation_error(
                f"must be a list, got {type(raw_headers).__name__}.",
                index=index,
                element_type=elem_type,
                field="headers",
            )
        raw_rows = elem.get("rows")
        if raw_rows is not None and not isinstance(raw_rows, list):
            raise _element_validation_error(
                f"must be a list of rows, got {type(raw_rows).__name__}.",
                index=index,
                element_type=elem_type,
                field="rows",
            )
        headers = raw_headers or []
        rows_data = raw_rows or []
        for row_idx, r_data in enumerate(rows_data):
            if not isinstance(r_data, (list, tuple)):
                raise _element_validation_error(
                    f"row {row_idx} must be a list, got {type(r_data).__name__}.",
                    index=index,
                    element_type=elem_type,
                    field="rows",
                )
        style = elem.get("style", "Table Grid")

        total_rows = len(rows_data) + (1 if headers else 0)
        total_cols = (
            len(headers) if headers else (len(rows_data[0]) if rows_data else 1)
        )
        try:
            validate_table_dimensions(total_rows, total_cols)
        except ValueError as exc:
            raise _element_validation_error(
                str(exc),
                index=index,
                element_type=elem_type,
                field="rows",
            ) from exc
        active_budget.add_table_cells(total_rows * total_cols)
        validated_style = (
            _validate_table_style(doc, style) if style is not None else None
        )

        table = doc.add_table(rows=total_rows, cols=total_cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        if validated_style is not None:
            table.style = validated_style

        row_iter = iter(table.rows)
        if headers:
            header_row = next(row_iter, None)
            if header_row is not None:
                for cell, h_text in zip(header_row.cells, headers[:total_cols]):
                    cell.text = str(h_text)
                    for run in cell.paragraphs[0].runs:
                        run.bold = True

        for row, r_data in zip(row_iter, rows_data):
            for cell, cell_value in zip(row.cells, r_data[:total_cols]):
                cell.text = str(cell_value)

        # Add empty spacing paragraph after table
        space_p = doc.add_paragraph()
        space_p.paragraph_format.space_after = Pt(4)
        return "table"

    elif elem_type in ("bullet_list", "bullet", "list"):
        items = elem.get("items", [])
        if not isinstance(items, (list, str)):
            raise _element_validation_error(
                f"must be a list or string, got {type(items).__name__}.",
                index=index,
                element_type=elem_type,
                field="items",
            )
        try:
            _render_list_items(doc, items, "List Bullet", budget=active_budget)
        except (TypeError, ValueError) as exc:
            raise _element_validation_error(
                str(exc),
                index=index,
                element_type=elem_type,
                field="items",
            ) from exc
        return "bullet_list"

    elif elem_type in ("numbered_list", "number_list"):
        items = elem.get("items", [])
        if not isinstance(items, (list, str)):
            raise _element_validation_error(
                f"must be a list or string, got {type(items).__name__}.",
                index=index,
                element_type=elem_type,
                field="items",
            )
        try:
            _render_list_items(doc, items, "List Number", budget=active_budget)
        except (TypeError, ValueError) as exc:
            raise _element_validation_error(
                str(exc),
                index=index,
                element_type=elem_type,
                field="items",
            ) from exc
        return "numbered_list"

    elif elem_type == "page_break":
        doc.add_page_break()
        return "page_break"

    elif elem_type in ("callout", "quote"):
        text = str(elem.get("text", ""))
        title = elem.get("title")
        raw_variant = elem.get("variant") or elem.get("alert_type")
        if raw_variant is not None:
            variant_key = str(raw_variant).strip().lower()
            if variant_key not in CALLOUT_VARIANTS:
                valid = ", ".join(sorted(CALLOUT_VARIANTS))
                raise _element_validation_error(
                    f"Unsupported callout variant '{raw_variant}'. Valid variants: {valid}.",
                    index=index,
                    element_type=elem_type,
                    field="variant",
                )
            _render_callout_box(
                doc,
                text=text,
                style=CALLOUT_VARIANTS[variant_key],
                title=title,
            )
            return "callout"

        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.right_indent = Cm(1.0)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        if title:
            title_run = p.add_run(f"{title}: ")
            title_run.bold = True
        add_inline_formatted_text(p, text)
        for run in p.runs:
            run.italic = True
        return "callout"

    elif elem_type in ("image", "picture"):
        raw_path = elem.get("path") or elem.get("image_path")
        resolved_img = validate_path(
            raw_path, PathAccess.SANDBOX_FILE_READ, param_name="image.path"
        )

        width_val: float | None = None
        if elem.get("width") is not None:
            width_val = _require_float_field(
                elem, "width", index=index, element_type=elem_type
            )
            if width_val <= 0:
                raise _element_validation_error(
                    f"Image width must be positive, got {elem.get('width')}.",
                    index=index,
                    element_type=elem_type,
                    field="width",
                )

        raw_align = elem.get("alignment", "center")
        resolved_align = (
            _normalize_alignment(raw_align, context="alignment")
            if raw_align is not None
            else WD_ALIGN_PARAGRAPH.CENTER
        )

        validate_image_header(resolved_img)

        active_budget.add_image_bytes(resolved_img.stat().st_size)

        p = doc.add_paragraph()
        p.alignment = resolved_align
        run = p.add_run()
        if width_val is not None:
            run.add_picture(str(resolved_img), width=Inches(width_val))
        else:
            run.add_picture(str(resolved_img))

        caption = elem.get("caption")
        if caption:
            cap_p = doc.add_paragraph()
            cap_p.alignment = resolved_align
            cap_run = cap_p.add_run(str(caption))
            cap_run.italic = True
            cap_run.font.size = Pt(9.5)
        return "image"

    elif elem_type == "toc":
        max_level = _require_int_field(
            elem, "max_level", 3, index=index, element_type=elem_type
        )
        core_add_table_of_contents(
            doc,
            title=str(elem.get("title", "Table of Contents")),
            max_level=validate_heading_level(
                max_level, param_name="max_level"
            ),
            page_break=bool(elem.get("page_break", True)),
        )
        return "toc"

    elif elem_type in ("references", "bibliography"):
        if elem.get("include_heading", True):
            ref_level = _require_int_field(
                elem, "level", 1, index=index, element_type=elem_type
            )
            doc.add_heading(
                str(elem.get("title", "References")),
                level=validate_heading_level(ref_level, param_name="level"),
            )
        hanging_cm = _require_float_field(
            elem, "hanging_indent_cm", 1.27, index=index, element_type=elem_type
        )
        ref_items = elem.get("items", [])
        if not isinstance(ref_items, list):
            raise _element_validation_error(
                f"must be a list, got {type(ref_items).__name__}.",
                index=index,
                element_type=elem_type,
                field="items",
            )
        for entry in ref_items:
            active_budget.add_items(1)
            if not isinstance(entry, (str, dict)):
                raise _element_validation_error(
                    f"each reference must be a string or dict, got {type(entry).__name__}.",
                    index=index,
                    element_type=elem_type,
                    field="items",
                )
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(hanging_cm)
            p.paragraph_format.first_line_indent = Cm(-hanging_cm)
            add_inline_formatted_text(p, _format_apa_reference(entry))
        return "references"

    elif elem_type == "title_block":
        title_text = elem.get("title")
        if title_text:
            p_title = doc.add_paragraph(str(title_text), style="Title")
            p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle_text = elem.get("subtitle")
        if subtitle_text:
            p_sub = doc.add_paragraph(str(subtitle_text), style="Subtitle")
            p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        meta_parts = [
            str(elem[k]) for k in ("author", "institution", "date") if elem.get(k)
        ]
        if meta_parts:
            p_meta = doc.add_paragraph(" | ".join(meta_parts))
            p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return "title_block"

    valid = ", ".join(SUPPORTED_ELEMENT_TYPES)
    raise _element_validation_error(
        f"Unknown element type '{elem_type}'. Supported element types: {valid}.",
        index=index,
        element_type=elem_type,
        field="type",
    )


def core_build_document(
    doc: DocumentType,
    title: str | None = None,
    author: str | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
    line_spacing: float | None = None,
    space_after: float | None = None,
    margins: dict[str, float] | None = None,
    orientation: str | None = None,
    header_text: str | None = None,
    footer_text: str | None = None,
    page_numbers: bool = False,
    preset: str | None = None,
    elements: list[dict[str, Any]] | None = None,
    page_size: str | None = None,
) -> dict[str, Any]:
    """Build a complete Word document in memory in a single pass.

    Returns:
        Summary dictionary with counts of elements created.
    """
    # Validate settings and all elements before mutating doc
    validate_margins(margins)
    validate_batch_elements(elements)
    if elements:
        for idx, elem in enumerate(elements):
            validate_element(doc, elem, index=idx)

    # Core properties
    if title:
        doc.core_properties.title = title
    if author:
        doc.core_properties.author = author

    # Apply typography, margins, header, and footer
    config_applied = apply_document_settings(
        doc=doc,
        font_name=font_name,
        font_size=font_size,
        line_spacing=line_spacing,
        space_after=space_after,
        margins=margins,
        orientation=orientation,
        header_text=header_text,
        footer_text=footer_text,
        page_numbers=page_numbers,
        preset=preset,
        page_size=page_size,
    )

    counts, total_created, rendered_summary = render_elements_batch(doc, elements)
    summary = rendered_summary if rendered_summary else "Document layout configured"

    return {
        "status": "success",
        "total_elements": total_created,
        "element_counts": counts,
        "config_applied": config_applied,
        "summary": summary,
    }


def parse_markdown_to_elements(markdown_text: str) -> list[dict[str, Any]]:
    """Convert standard markdown text into a list of structured document elements."""
    elements: list[dict[str, Any]] = []
    lines = markdown_text.splitlines()
    in_table = False
    table_headers: list[str] = []
    table_rows: list[list[str]] = []
    quote_lines: list[str] = []

    def flush_table() -> None:
        nonlocal in_table, table_headers, table_rows
        if in_table and table_headers:
            elements.append(
                {
                    "type": "table",
                    "headers": table_headers,
                    "rows": table_rows,
                    "style": "Table Grid",
                }
            )
        in_table = False
        table_headers = []
        table_rows = []

    def flush_quote() -> None:
        nonlocal quote_lines
        if not quote_lines:
            return
        first_line = quote_lines[0]
        alert_match = _ALERT_MARKER_RE.match(first_line)
        if alert_match:
            variant = alert_match.group(1).lower()
            parts = (
                [alert_match.group(2).strip()] if alert_match.group(2).strip() else []
            )
            parts.extend(q for q in quote_lines[1:] if q)
            elements.append(
                {"type": "callout", "variant": variant, "text": " ".join(parts)}
            )
        else:
            body = " ".join(q for q in quote_lines if q)
            elements.append({"type": "callout", "text": body})
        quote_lines = []

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            flush_table()
            flush_quote()
            continue

        if line == ">" or line.startswith("> "):
            flush_table()
            quote_lines.append(line[2:].strip() if line.startswith("> ") else "")
            continue
        else:
            flush_quote()

        # Check for table line
        if line.startswith("|") and line.endswith("|"):
            cells = [c.strip() for c in line.split("|")[1:-1]]
            # Check if divider line like |---|---|
            if all(re.match(r"^:?-+:?$", c) for c in cells):
                continue
            if not in_table:
                in_table = True
                table_headers = cells
            else:
                table_rows.append(cells)
            continue
        else:
            flush_table()

        # Page break
        if line in ("---", "***", "___"):
            elements.append({"type": "page_break"})
            continue

        # Headings
        if line.startswith("#"):
            match = re.match(r"^(#{1,6})\s+(.*)$", line)
            if match:
                level = len(match.group(1))
                heading_text = match.group(2).strip()
                elements.append(
                    {"type": "heading", "level": level, "text": heading_text}
                )
                continue

        # Bullet list (supports nested indentation and groups consecutive items)
        if line.startswith(("- ", "* ", "+ ")):
            indent = len(raw_line) - len(raw_line.lstrip(" \t"))
            level = indent // 2
            item_val: str | dict[str, Any] = (
                {"text": line[2:].strip(), "level": level}
                if level > 0
                else line[2:].strip()
            )
            if elements and elements[-1]["type"] == "bullet_list":
                elements[-1]["items"].append(item_val)
            else:
                elements.append({"type": "bullet_list", "items": [item_val]})
            continue

        # Numbered list (supports nested indentation and groups consecutive items)
        num_match = re.match(r"^\d+\.\s+(.*)$", line)
        if num_match:
            indent = len(raw_line) - len(raw_line.lstrip(" \t"))
            level = indent // 2
            item_val = (
                {"text": num_match.group(1).strip(), "level": level}
                if level > 0
                else num_match.group(1).strip()
            )
            if elements and elements[-1]["type"] == "numbered_list":
                elements[-1]["items"].append(item_val)
            else:
                elements.append({"type": "numbered_list", "items": [item_val]})
            continue

        # Standard paragraph
        elements.append({"type": "paragraph", "text": line})

    flush_table()
    flush_quote()
    return elements


def core_create_from_markdown(
    doc: DocumentType,
    markdown_content: str,
    title: str | None = None,
    author: str | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
    line_spacing: float | None = None,
    space_after: float | None = None,
    margins: dict[str, float] | None = None,
    header_text: str | None = None,
    footer_text: str | None = None,
    page_numbers: bool = False,
    preset: str | None = None,
    page_size: str | None = None,
) -> dict[str, Any]:
    """Parse Markdown content and build Word document in a single pass."""
    elements = parse_markdown_to_elements(markdown_content)
    return core_build_document(
        doc=doc,
        title=title,
        author=author,
        font_name=font_name,
        font_size=font_size,
        line_spacing=line_spacing,
        space_after=space_after,
        margins=margins,
        header_text=header_text,
        footer_text=footer_text,
        page_numbers=page_numbers,
        preset=preset,
        elements=elements,
        page_size=page_size,
    )
