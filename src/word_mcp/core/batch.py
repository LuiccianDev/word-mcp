"""Batch and composite document building operations for Word MCP.

This module provides high-efficiency in-memory document building, allowing
full documents with typography, margins, line spacing, headers, footers,
tables, lists, and headings to be generated in a single pass.
"""

from __future__ import annotations

import logging
import re
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from typing import Any

from docx.document import Document as DocumentType
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.text.run import Run

from word_mcp.core.content import core_add_table_of_contents
from word_mcp.core.links import validate_hyperlink_url
from word_mcp.core.presets import (
    apply_profile_typography,
    resolve_page_size,
    resolve_profile,
)
from word_mcp.core.tables import validate_table_dimensions
from word_mcp.validation.document_validators import PathAccess, validate_path


logger = logging.getLogger(__name__)

MAX_BATCH_ELEMENTS = 5_000
MAX_LIST_DEPTH = 10


def validate_batch_elements(elements: list[dict[str, Any]] | None) -> None:
    """Enforce bounded batch element count."""
    if elements is not None and len(elements) > MAX_BATCH_ELEMENTS:
        raise ValueError(
            f"Batch elements count ({len(elements)}) exceeds maximum limit ({MAX_BATCH_ELEMENTS})."
        )


def render_elements_batch(
    doc: DocumentType, elements: list[dict[str, Any]] | None
) -> tuple[dict[str, int], int, str]:
    """Validate and render a list of elements into doc, returning (counts, total, summary)."""
    validate_batch_elements(elements)
    counts: dict[str, int] = {}
    if elements:
        for elem in elements:
            if isinstance(elem, dict):
                t = render_element(doc, elem)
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


@dataclass(frozen=True)
class DocumentSettings:
    """Immutable configuration for document-wide styles, page setup, and headers/footers."""

    font_name: str | None = None
    font_size: float | None = None
    line_spacing: float | None = None
    space_after: float | None = None
    margins: dict[str, float] | None = None
    orientation: str | None = None
    header_text: str | None = None
    footer_text: str | None = None
    page_numbers: bool = False
    preset: str | None = None
    page_size: str | None = None


_PROFILE_OVERRIDE_FIELDS = (
    "font_name",
    "font_size",
    "line_spacing",
    "space_after",
    "margins",
    "page_size",
)
_MARGIN_SIDES = ("top", "bottom", "left", "right")


def _resolve_document_settings(
    settings: DocumentSettings | None, overrides: dict[str, Any]
) -> DocumentSettings:
    """Merge an optional DocumentSettings instance with keyword overrides."""
    if settings is None:
        return DocumentSettings(**overrides)
    if overrides:
        return replace(settings, **overrides)
    return settings


def _build_profile_config(settings: DocumentSettings) -> dict[str, Any]:
    """Resolve preset defaults and apply explicit DocumentSettings overrides."""
    config = resolve_profile(settings.preset)
    for field_name in _PROFILE_OVERRIDE_FIELDS:
        value = getattr(settings, field_name)
        if value is not None:
            config[field_name] = value
    return config


def _apply_section_geometry(
    section: Any, width: Any, height: Any, orientation: str
) -> None:
    """Apply page orientation and dimensions to a document section."""
    if orientation == "landscape":
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = max(width, height)
        section.page_height = min(width, height)
    else:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width = min(width, height)
        section.page_height = max(width, height)


def _apply_section_margins(section: Any, margins: dict[str, float]) -> None:
    """Apply top/bottom/left/right margins in centimeters to a document section."""
    for side in _MARGIN_SIDES:
        if side in margins:
            setattr(section, f"{side}_margin", Cm(float(margins[side])))


def _style_running_text(paragraph: Any) -> None:
    """Apply subtle gray 8.5pt styling to the first run of a header or footer."""
    if paragraph.runs:
        paragraph.runs[0].font.size = Pt(8.5)
        paragraph.runs[0].font.color.rgb = RGBColor(128, 128, 128)


def _apply_section_headers_footers(section: Any, settings: DocumentSettings) -> None:
    """Configure running header, footer, and optional PAGE field on a section."""
    if settings.header_text:
        header_para = section.header.paragraphs[0]
        header_para.text = settings.header_text
        header_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _style_running_text(header_para)

    if settings.footer_text or settings.page_numbers:
        footer_para = section.footer.paragraphs[0]
        footer_para.text = settings.footer_text or ""
        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if settings.page_numbers:
            if settings.footer_text:
                footer_para.add_run(" | Page ")
            apply_page_number_field(footer_para)
        _style_running_text(footer_para)


def apply_document_settings(
    doc: DocumentType,
    settings: DocumentSettings | None = None,
    **overrides: Any,
) -> dict[str, Any]:
    """Configure document-wide styles, page setup, header, and footer."""
    effective = _resolve_document_settings(settings, overrides)
    config = _build_profile_config(effective)

    if effective.orientation is not None and effective.orientation.lower() not in (
        "portrait",
        "landscape",
    ):
        raise ValueError("Orientation must be 'portrait' or 'landscape'")

    orient = (effective.orientation or "portrait").lower()
    width, height = resolve_page_size(str(config.get("page_size", "letter")))
    apply_profile_typography(doc, config)

    margins = config.get("margins", {})
    for section in doc.sections:
        _apply_section_geometry(section, width, height, orient)
        _apply_section_margins(section, margins)
        _apply_section_headers_footers(section, effective)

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
    doc: DocumentType, items: Any, style_name: str, base_level: int = 0
) -> None:
    """Render flat or nested list items with dynamic indentation."""
    if base_level > MAX_LIST_DEPTH:
        raise ValueError(
            f"List nesting depth ({base_level}) exceeds maximum limit ({MAX_LIST_DEPTH})."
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
            p = doc.add_paragraph(style=style_name)
            if level > 0:
                p.paragraph_format.left_indent = Cm(0.63 * level)
            add_inline_formatted_text(p, text)
            children = item.get("children")
            if children:
                _render_list_items(doc, children, style_name, base_level=level + 1)
        elif isinstance(item, list):
            _render_list_items(doc, item, style_name, base_level=base_level + 1)
        else:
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


ElementHandler = Callable[[DocumentType, dict[str, Any]], str]


def _render_heading(doc: DocumentType, elem: dict[str, Any]) -> str:
    level = int(elem.get("level", 1))
    text = elem.get("text", "")
    p = doc.add_heading(text, level=min(max(level, 1), 9))
    align = elem.get("alignment")
    if align in ALIGNMENT_MAP:
        p.alignment = ALIGNMENT_MAP[align]
    return "heading"


def _render_paragraph(doc: DocumentType, elem: dict[str, Any]) -> str:
    text = elem.get("text", "")
    p = doc.add_paragraph()
    add_inline_formatted_text(p, text)

    align = elem.get("alignment")
    if align in ALIGNMENT_MAP:
        p.alignment = ALIGNMENT_MAP[align]
    if "space_after" in elem:
        p.paragraph_format.space_after = Pt(float(elem["space_after"]))
    if "line_spacing" in elem:
        p.paragraph_format.line_spacing = float(elem["line_spacing"])
    if elem.get("bold"):
        for run in p.runs:
            run.bold = True
    if elem.get("italic"):
        for run in p.runs:
            run.italic = True
    return "paragraph"


def _populate_table_rows(
    table: Any,
    headers: list[Any],
    rows_data: list[list[Any]],
    total_cols: int,
) -> None:
    """Write header and body cells into an initialized python-docx table."""
    current_row = 0
    if headers:
        hdr_cells = table.rows[0].cells
        for idx, h_text in enumerate(headers[:total_cols]):
            hdr_cells[idx].text = str(h_text)
            for run in hdr_cells[idx].paragraphs[0].runs:
                run.bold = True
        current_row = 1

    for r_data in rows_data:
        if current_row >= len(table.rows):
            break
        row_cells = table.rows[current_row].cells
        for c_idx, cell_value in enumerate(r_data[:total_cols]):
            row_cells[c_idx].text = str(cell_value)
        current_row += 1


def _render_table(doc: DocumentType, elem: dict[str, Any]) -> str:
    headers = elem.get("headers", [])
    rows_data = elem.get("rows", [])
    style = elem.get("style", "Table Grid")

    total_rows = len(rows_data) + (1 if headers else 0)
    total_cols = len(headers) if headers else (len(rows_data[0]) if rows_data else 1)
    validate_table_dimensions(total_rows, total_cols)

    table = doc.add_table(rows=total_rows, cols=total_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    try:
        table.style = style
    except KeyError:
        logger.warning(
            "Table style '%s' not found in document; using default style.",
            style,
        )

    _populate_table_rows(table, headers, rows_data, total_cols)

    # Add empty spacing paragraph after table
    space_p = doc.add_paragraph()
    space_p.paragraph_format.space_after = Pt(4)
    return "table"


def _render_bullet_list(doc: DocumentType, elem: dict[str, Any]) -> str:
    _render_list_items(doc, elem.get("items", []), "List Bullet")
    return "bullet_list"


def _render_numbered_list(doc: DocumentType, elem: dict[str, Any]) -> str:
    _render_list_items(doc, elem.get("items", []), "List Number")
    return "numbered_list"


def _render_page_break(doc: DocumentType, elem: dict[str, Any]) -> str:
    doc.add_page_break()
    return "page_break"


def _render_callout(doc: DocumentType, elem: dict[str, Any]) -> str:
    text = str(elem.get("text", ""))
    title = elem.get("title")
    raw_variant = elem.get("variant") or elem.get("alert_type")
    if raw_variant is not None:
        variant_key = str(raw_variant).strip().lower()
        if variant_key not in CALLOUT_VARIANTS:
            valid = ", ".join(sorted(CALLOUT_VARIANTS))
            raise ValueError(
                f"Unsupported callout variant '{raw_variant}'. Valid variants: {valid}."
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


def _render_image(doc: DocumentType, elem: dict[str, Any]) -> str:
    raw_path = elem.get("path") or elem.get("image_path")
    resolved_img = validate_path(
        raw_path, PathAccess.SANDBOX_FILE_READ, param_name="image.path"
    )

    width = elem.get("width")
    if width is not None and float(width) <= 0:
        raise ValueError(f"Image width must be positive, got {width}")

    p = doc.add_paragraph()
    align_str = str(elem.get("alignment", "center")).lower()
    if align_str in ALIGNMENT_MAP:
        p.alignment = ALIGNMENT_MAP[align_str]
    run = p.add_run()
    if width is not None:
        run.add_picture(str(resolved_img), width=Inches(float(width)))
    else:
        run.add_picture(str(resolved_img))

    caption = elem.get("caption")
    if caption:
        cap_p = doc.add_paragraph()
        if align_str in ALIGNMENT_MAP:
            cap_p.alignment = ALIGNMENT_MAP[align_str]
        cap_run = cap_p.add_run(str(caption))
        cap_run.italic = True
        cap_run.font.size = Pt(9.5)
    return "image"


def _render_toc(doc: DocumentType, elem: dict[str, Any]) -> str:
    core_add_table_of_contents(
        doc,
        title=str(elem.get("title", "Table of Contents")),
        max_level=int(elem.get("max_level", 3)),
        page_break=bool(elem.get("page_break", True)),
    )
    return "toc"


def _render_references(doc: DocumentType, elem: dict[str, Any]) -> str:
    if elem.get("include_heading", True):
        doc.add_heading(
            str(elem.get("title", "References")),
            level=min(max(int(elem.get("level", 1)), 1), 9),
        )
    hanging_cm = float(elem.get("hanging_indent_cm", 1.27))
    for entry in elem.get("items", []):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(hanging_cm)
        p.paragraph_format.first_line_indent = Cm(-hanging_cm)
        add_inline_formatted_text(p, _format_apa_reference(entry))
    return "references"


def _render_title_block(doc: DocumentType, elem: dict[str, Any]) -> str:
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


ELEMENT_HANDLERS: dict[str, ElementHandler] = {
    "heading": _render_heading,
    "paragraph": _render_paragraph,
    "table": _render_table,
    "bullet_list": _render_bullet_list,
    "bullet": _render_bullet_list,
    "list": _render_bullet_list,
    "numbered_list": _render_numbered_list,
    "number_list": _render_numbered_list,
    "page_break": _render_page_break,
    "callout": _render_callout,
    "quote": _render_callout,
    "image": _render_image,
    "picture": _render_image,
    "toc": _render_toc,
    "references": _render_references,
    "bibliography": _render_references,
    "title_block": _render_title_block,
}


def render_element(doc: DocumentType, elem: dict[str, Any]) -> str:
    """Render a single content element dictionary into the docx Document.

    Returns:
        Type of rendered element.
    """
    elem_type = str(elem.get("type", "paragraph")).lower()
    handler = ELEMENT_HANDLERS.get(elem_type)
    if handler is None:
        valid = ", ".join(SUPPORTED_ELEMENT_TYPES)
        raise ValueError(
            f"Unknown element type '{elem_type}'. Supported element types: {valid}."
        )
    return handler(doc, elem)


def core_build_document(
    doc: DocumentType,
    title: str | None = None,
    author: str | None = None,
    elements: list[dict[str, Any]] | None = None,
    settings: DocumentSettings | None = None,
    **setting_kwargs: Any,
) -> dict[str, Any]:
    """Build a complete Word document in memory in a single pass.

    Returns:
        Summary dictionary with counts of elements created.
    """
    if title:
        doc.core_properties.title = title
    if author:
        doc.core_properties.author = author

    effective_settings = _resolve_document_settings(settings, setting_kwargs)
    config_applied = apply_document_settings(doc=doc, settings=effective_settings)

    counts, total_created, rendered_summary = render_elements_batch(doc, elements)
    summary = rendered_summary if rendered_summary else "Document layout configured"

    return {
        "status": "success",
        "total_elements": total_created,
        "element_counts": counts,
        "config_applied": config_applied,
        "summary": summary,
    }


_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
_NUMBERED_LIST_RE = re.compile(r"^\d+\.\s+(.*)$")
_TABLE_DIVIDER_CELL_RE = re.compile(r"^:?-+:?$")


@dataclass
class _MarkdownParseState:
    """Mutable parser state for converting Markdown lines into batch elements."""

    elements: list[dict[str, Any]] = field(default_factory=list)
    in_table: bool = False
    table_headers: list[str] = field(default_factory=list)
    table_rows: list[list[str]] = field(default_factory=list)
    quote_lines: list[str] = field(default_factory=list)

    def flush_table(self) -> None:
        if self.in_table and self.table_headers:
            self.elements.append(
                {
                    "type": "table",
                    "headers": self.table_headers,
                    "rows": self.table_rows,
                    "style": "Table Grid",
                }
            )
        self.in_table = False
        self.table_headers = []
        self.table_rows = []

    def flush_quote(self) -> None:
        if not self.quote_lines:
            return
        first_line = self.quote_lines[0]
        alert_match = _ALERT_MARKER_RE.match(first_line)
        if alert_match:
            variant = alert_match.group(1).lower()
            lead = alert_match.group(2).strip()
            parts = [lead] if lead else []
            parts.extend(q for q in self.quote_lines[1:] if q)
            self.elements.append(
                {"type": "callout", "variant": variant, "text": " ".join(parts)}
            )
        else:
            body = " ".join(q for q in self.quote_lines if q)
            self.elements.append({"type": "callout", "text": body})
        self.quote_lines = []

    def flush_all(self) -> None:
        self.flush_table()
        self.flush_quote()

    def _append_list_item(self, list_type: str, raw_line: str, text: str) -> None:
        indent = len(raw_line) - len(raw_line.lstrip(" \t"))
        level = indent // 2
        item_val: str | dict[str, Any] = (
            {"text": text, "level": level} if level > 0 else text
        )
        if self.elements and self.elements[-1]["type"] == list_type:
            self.elements[-1]["items"].append(item_val)
        else:
            self.elements.append({"type": list_type, "items": [item_val]})

    def _consume_quote(self, line: str) -> bool:
        if line == ">" or line.startswith("> "):
            self.flush_table()
            self.quote_lines.append(line[2:].strip() if line.startswith("> ") else "")
            return True
        self.flush_quote()
        return False

    def _consume_table(self, line: str) -> bool:
        if line.startswith("|") and line.endswith("|"):
            cells = [c.strip() for c in line.split("|")[1:-1]]
            if all(_TABLE_DIVIDER_CELL_RE.match(c) for c in cells):
                return True
            if not self.in_table:
                self.in_table = True
                self.table_headers = cells
            else:
                self.table_rows.append(cells)
            return True
        self.flush_table()
        return False

    def _consume_block_line(self, raw_line: str, line: str) -> None:
        if line in ("---", "***", "___"):
            self.elements.append({"type": "page_break"})
            return
        if line.startswith("#"):
            match = _HEADING_RE.match(line)
            if match:
                self.elements.append(
                    {
                        "type": "heading",
                        "level": len(match.group(1)),
                        "text": match.group(2).strip(),
                    }
                )
                return
        if line.startswith(("- ", "* ", "+ ")):
            self._append_list_item("bullet_list", raw_line, line[2:].strip())
            return
        num_match = _NUMBERED_LIST_RE.match(line)
        if num_match:
            self._append_list_item(
                "numbered_list", raw_line, num_match.group(1).strip()
            )
            return
        self.elements.append({"type": "paragraph", "text": line})

    def feed_line(self, raw_line: str) -> None:
        line = raw_line.strip()
        if not line:
            self.flush_all()
            return
        if self._consume_quote(line):
            return
        if self._consume_table(line):
            return
        self._consume_block_line(raw_line, line)


def parse_markdown_to_elements(markdown_text: str) -> list[dict[str, Any]]:
    """Convert standard markdown text into a list of structured document elements."""
    state = _MarkdownParseState()
    for raw_line in markdown_text.splitlines():
        state.feed_line(raw_line)
    state.flush_all()
    return state.elements


def core_create_from_markdown(
    doc: DocumentType,
    markdown_content: str,
    title: str | None = None,
    author: str | None = None,
    settings: DocumentSettings | None = None,
    **setting_kwargs: Any,
) -> dict[str, Any]:
    """Parse Markdown content and build Word document in a single pass."""
    elements = parse_markdown_to_elements(markdown_content)
    return core_build_document(
        doc=doc,
        title=title,
        author=author,
        elements=elements,
        settings=settings,
        **setting_kwargs,
    )
