"""Parity and regression tests verifying batch.py delegates to core domain primitives."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import pytest
from docx import Document
from docx.enum.section import WD_ORIENTATION, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from word_mcp.core.batch import (
    CALLOUT_VARIANTS,
    _render_callout_box,
    add_inline_formatted_text,
    apply_document_settings,
    core_build_document,
    core_create_from_markdown,
    render_element,
)
from word_mcp.core.content import add_heading_paragraph, core_add_heading
from word_mcp.core.headers_footers import (
    core_set_section_footer,
    core_set_section_header,
    set_section_footer,
    set_section_header,
)
from word_mcp.core.links import append_hyperlink_to_paragraph, core_add_hyperlink
from word_mcp.core.properties import apply_section_page_layout, core_set_page_layout
from word_mcp.core.tables import (
    create_styled_table,
    set_cell_border,
    set_cell_margins,
    set_cell_shading,
    set_table_width,
)


def _extract_hyperlink_run_color_attrs(
    paragraph: object,
) -> list[tuple[str | None, str | None, bool]]:
    """Return (rgb_val, theme_color, has_underline) for every w:hyperlink run in paragraph."""
    results: list[tuple[str | None, str | None, bool]] = []
    for hl in paragraph._p.findall(qn("w:hyperlink")):  # type: ignore[attr-defined]
        run_el = hl.find(qn("w:r"))
        assert run_el is not None
        r_pr = run_el.find(qn("w:rPr"))
        assert r_pr is not None
        color_el = r_pr.find(qn("w:color"))
        assert color_el is not None
        u_el = r_pr.find(qn("w:u"))
        results.append(
            (
                color_el.get(qn("w:val")),
                color_el.get(qn("w:themeColor")),
                u_el is not None,
            )
        )
    return results


# ---------------------------------------------------------------------------
# 1. Hyperlinks parity
# ---------------------------------------------------------------------------


def test_hyperlink_parity_between_granular_and_batch() -> None:
    """Granular core_add_hyperlink, build_document, and create_from_markdown emit identical hyperlink styling."""
    granular_doc = Document()
    granular_doc.add_paragraph("See ")
    core_add_hyperlink(granular_doc, 0, "Example", url="https://example.com")
    core_add_hyperlink(granular_doc, 0, "Section 1", bookmark="sec 1")

    batch_doc = Document()
    core_build_document(
        batch_doc,
        elements=[
            {
                "type": "paragraph",
                "text": "See [Example](https://example.com) and [Section 1](#sec_1)",
            }
        ],
    )

    md_doc = Document()
    core_create_from_markdown(
        md_doc,
        "See [Example](https://example.com) and [Section 1](#sec_1)",
    )

    granular_attrs = _extract_hyperlink_run_color_attrs(granular_doc.paragraphs[0])
    batch_attrs = _extract_hyperlink_run_color_attrs(batch_doc.paragraphs[0])
    md_attrs = _extract_hyperlink_run_color_attrs(md_doc.paragraphs[0])

    assert len(granular_attrs) == 2
    assert batch_attrs == granular_attrs
    assert md_attrs == granular_attrs

    for val, theme_color, has_underline in batch_attrs:
        assert theme_color is not None
        assert has_underline is True
        assert val == "000000"


def test_hyperlink_invalid_url_raises_in_primitive_and_degrades_in_markdown() -> None:
    """append_hyperlink_to_paragraph raises ValueError on invalid URLs; markdown degrades to literal text."""
    doc = Document()
    p = doc.add_paragraph()

    with pytest.raises(ValueError):
        append_hyperlink_to_paragraph(p, "Bad", url="javascript:alert(1)")

    with pytest.raises(ValueError):
        core_add_hyperlink(doc, 0, "Bad", url="file:///etc/passwd")

    add_inline_formatted_text(
        p, "Click [Unsafe](javascript:alert(1)) or [Safe](https://example.com)."
    )
    hyperlinks = p._p.findall(qn("w:hyperlink"))
    assert len(hyperlinks) == 1
    assert "[Unsafe](javascript:alert(1))" in p.text


# ---------------------------------------------------------------------------
# 2. Page layout parity
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("orientation", "page_size"),
    [
        ("portrait", "letter"),
        ("landscape", "letter"),
        ("portrait", "a4"),
        ("landscape", "a4"),
        ("landscape", "legal"),
    ],
)
def test_page_layout_parity_between_granular_and_batch(
    orientation: str, page_size: str
) -> None:
    """core_set_page_layout and apply_document_settings produce identical section geometry."""
    granular_doc = Document()
    core_set_page_layout(
        granular_doc, section_idx=0, orientation=orientation, page_size=page_size
    )

    batch_doc = Document()
    apply_document_settings(batch_doc, orientation=orientation, page_size=page_size)

    g_sec = granular_doc.sections[0]
    b_sec = batch_doc.sections[0]
    assert b_sec.orientation == g_sec.orientation
    assert b_sec.page_width == g_sec.page_width
    assert b_sec.page_height == g_sec.page_height
    if orientation == "landscape":
        assert b_sec.orientation == WD_ORIENTATION.LANDSCAPE
        assert b_sec.page_width > b_sec.page_height
    else:
        assert b_sec.orientation == WD_ORIENTATION.PORTRAIT
        assert b_sec.page_height > b_sec.page_width


def test_page_layout_invalid_orientation_error_parity() -> None:
    """Invalid orientation raises identical ValueError in primitive, granular, and batch flows."""
    doc = Document()
    with pytest.raises(
        ValueError, match="Orientation must be 'portrait' or 'landscape'"
    ):
        apply_section_page_layout(doc.sections[0], orientation="diagonal")

    with pytest.raises(
        ValueError, match="Orientation must be 'portrait' or 'landscape'"
    ):
        core_set_page_layout(doc, section_idx=0, orientation="diagonal")

    with pytest.raises(
        ValueError, match="Orientation must be 'portrait' or 'landscape'"
    ):
        apply_document_settings(doc, orientation="diagonal")


# ---------------------------------------------------------------------------
# 3. Headers and footers parity
# ---------------------------------------------------------------------------


def test_headers_footers_multi_section_unlink_and_styling_in_batch() -> None:
    """build_document unlinks headers/footers across multiple sections and preserves batch styling."""
    doc = Document()
    doc.add_section(WD_SECTION.NEW_PAGE)
    assert len(doc.sections) == 2

    apply_document_settings(
        doc,
        header_text="Confidential Header",
        footer_text="ACME Corp",
        page_numbers=True,
    )

    for section in doc.sections:
        assert section.header.is_linked_to_previous is False
        assert section.footer.is_linked_to_previous is False

        h_para = section.header.paragraphs[0]
        assert h_para.text == "Confidential Header"
        assert h_para.alignment == WD_ALIGN_PARAGRAPH.RIGHT
        assert h_para.runs[0].font.size == Pt(8.5)
        assert h_para.runs[0].font.color.rgb == RGBColor(128, 128, 128)

        f_para = section.footer.paragraphs[0]
        assert "ACME Corp" in f_para.text
        assert " | Page " in f_para.text
        assert f_para.alignment == WD_ALIGN_PARAGRAPH.CENTER
        assert f_para.runs[0].font.size == Pt(8.5)
        assert f_para.runs[0].font.color.rgb == RGBColor(128, 128, 128)
        fld_simples = f_para._p.findall(f".//{qn('w:fldSimple')}")
        assert any(el.get(qn("w:instr")) == "PAGE" for el in fld_simples)


def test_headers_footers_handle_empty_paragraphs_list() -> None:
    """set_section_header, set_section_footer, and apply_document_settings succeed when paragraphs is empty."""
    doc = Document()
    section = doc.sections[0]
    # Remove default empty paragraph from header and footer XML
    for p in list(section.header.paragraphs):
        p._element.getparent().remove(p._element)
    for p in list(section.footer.paragraphs):
        p._element.getparent().remove(p._element)
    assert len(section.header.paragraphs) == 0
    assert len(section.footer.paragraphs) == 0

    apply_document_settings(doc, header_text="Fresh Header", footer_text="Fresh Footer")
    assert section.header.paragraphs[0].text == "Fresh Header"
    assert section.footer.paragraphs[0].text == "Fresh Footer"

    # Also verify primitives directly and granular parity
    doc2 = Document()
    sec2 = doc2.sections[0]
    for p in list(sec2.header.paragraphs):
        p._element.getparent().remove(p._element)
    p_h = set_section_header(sec2, "Direct Header")
    p_f = set_section_footer(sec2, "Direct Footer")
    assert p_h.text == "Direct Header"
    assert p_f.text == "Direct Footer"

    doc3 = Document()
    core_set_section_header(doc3, "Granular Header", section_idx=0)
    core_set_section_footer(doc3, "Granular Footer", section_idx=0)
    assert doc3.sections[0].header.is_linked_to_previous is False
    assert doc3.sections[0].footer.is_linked_to_previous is False


# ---------------------------------------------------------------------------
# 4. Tables and callouts idempotency and safe style parity
# ---------------------------------------------------------------------------


def test_table_and_cell_primitives_are_idempotent() -> None:
    """Re-applying shading, margins, borders, and table width replaces XML nodes without duplication."""
    doc = Document()
    table = create_styled_table(doc, rows=1, cols=1, style=None)
    cell = table.cell(0, 0)

    # Apply twice with different values
    set_table_width(table, 4000, unit="pct")
    set_table_width(table, 5000, unit="pct")
    tbl_widths = table._tbl.tblPr.findall(qn("w:tblW"))
    assert len(tbl_widths) == 1
    assert tbl_widths[0].get(qn("w:w")) == "5000"

    set_cell_shading(cell, "112233")
    set_cell_shading(cell, "AABBCC")
    tc_pr = cell._tc.tcPr
    shds = tc_pr.findall(qn("w:shd"))
    assert len(shds) == 1
    assert shds[0].get(qn("w:fill")) == "AABBCC"

    set_cell_margins(cell, top=100, left=150, bottom=100, right=150)
    set_cell_margins(cell, top=120, left=200, bottom=120, right=160)
    tc_mars = tc_pr.findall(qn("w:tcMar"))
    assert len(tc_mars) == 1
    assert len(tc_mars[0].findall(qn("w:top"))) == 1
    assert tc_mars[0].find(qn("w:top")).get(qn("w:w")) == "120"
    assert tc_mars[0].find(qn("w:left")).get(qn("w:w")) == "200"

    set_cell_border(cell, left=True, val="single", sz=12, color="000000")
    set_cell_border(cell, left=True, val="single", sz=24, color="0969DA")
    tc_borders = tc_pr.findall(qn("w:tcBorders"))
    assert len(tc_borders) == 1
    lefts = tc_borders[0].findall(qn("w:left"))
    assert len(lefts) == 1
    assert lefts[0].get(qn("w:color")) == "0969DA"
    assert lefts[0].get(qn("w:sz")) == "24"


def test_callout_and_table_missing_style_handling() -> None:
    """Callout rendering emits single clean XML nodes and missing table style falls back safely."""
    doc = Document()
    _render_callout_box(doc, "Check this detail.", CALLOUT_VARIANTS["note"])
    cell = doc.tables[0].cell(0, 0)
    tc_pr = cell._tc.tcPr
    assert len(tc_pr.findall(qn("w:shd"))) == 1
    assert len(tc_pr.findall(qn("w:tcBorders"))) == 1
    assert len(tc_pr.findall(qn("w:tcMar"))) == 1

    # Missing style name should not raise in render_element("table") or create_styled_table
    render_element(
        doc,
        {
            "type": "table",
            "headers": ["A", "B"],
            "rows": [["1", "2"]],
            "style": "NonExistentTableStyleXYZ",
        },
    )
    assert len(doc.tables) == 2
    assert doc.tables[1].rows[0].cells[0].text == "A"
    assert doc.tables[1].rows[1].cells[1].text == "2"


# ---------------------------------------------------------------------------
# 5. Headings parity and fallback
# ---------------------------------------------------------------------------


def test_heading_fallback_parity_across_granular_batch_and_references() -> None:
    """Granular core_add_heading, batch heading, and batch references share ensure_heading_style and Normal fallback."""
    granular_doc = Document()
    with patch.object(
        granular_doc, "add_heading", side_effect=KeyError("Heading 1 missing")
    ):
        meta = core_add_heading(granular_doc, "Fallback Title", level=1)
    assert meta["fallback_applied"] is True
    g_para = granular_doc.paragraphs[0]
    assert g_para.style.name == "Normal"
    assert g_para.runs[0].bold is True
    assert g_para.runs[0].font.size == Pt(16)

    batch_doc = Document()
    with patch.object(
        batch_doc, "add_heading", side_effect=KeyError("Heading 2 missing")
    ):
        render_element(
            batch_doc,
            {
                "type": "heading",
                "text": "Batch Heading",
                "level": 2,
                "alignment": "center",
            },
        )
        render_element(
            batch_doc,
            {
                "type": "references",
                "title": "Works Cited",
                "level": 1,
                "items": ["Smith, J. (2025). Study."],
            },
        )

    h_para = batch_doc.paragraphs[0]
    assert h_para.text == "Batch Heading"
    assert h_para.style.name == "Normal"
    assert h_para.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert h_para.runs[0].bold is True
    assert h_para.runs[0].font.size == Pt(14)

    ref_heading = batch_doc.paragraphs[1]
    assert ref_heading.text == "Works Cited"
    assert ref_heading.style.name == "Normal"
    assert ref_heading.runs[0].bold is True
    assert ref_heading.runs[0].font.size == Pt(16)


def test_add_heading_paragraph_invokes_ensure_heading_style() -> None:
    """add_heading_paragraph calls ensure_heading_style and returns paragraph + metadata."""
    doc = Document()
    with patch("word_mcp.core.content.ensure_heading_style") as mock_ensure:
        para, meta = add_heading_paragraph(doc, "Chapter 1", level=1)
    mock_ensure.assert_called_once_with(doc)
    assert para.text == "Chapter 1"
    assert meta == {"heading_text": "Chapter 1", "heading_level": 1}


# ---------------------------------------------------------------------------
# 6. Static contract: batch.py has no manual duplication
# ---------------------------------------------------------------------------


def test_batch_module_has_no_duplicated_ooxml_or_heading_calls() -> None:
    """batch.py delegates hyperlinks, shading, borders, margins, orientation, and headings to core modules."""
    batch_source = (
        Path(__file__).resolve().parent.parent
        / "src"
        / "word_mcp"
        / "core"
        / "batch.py"
    ).read_text(encoding="utf-8")

    assert 'OxmlElement("w:hyperlink")' not in batch_source
    assert "w:shd" not in batch_source
    assert "w:tcBorders" not in batch_source
    assert "w:tcMar" not in batch_source
    assert "doc.add_heading(" not in batch_source
    assert "Orientation must be 'portrait' or 'landscape'" not in batch_source
    assert "except Exception:" not in batch_source
    # Ensure pre-existing duplicate nodes are cleaned when primitives run on pre-populated tcPr
    doc = Document()
    table = create_styled_table(doc, rows=1, cols=1, style=None)
    tc_pr = table.cell(0, 0)._tc.get_or_add_tcPr()
    tc_pr.append(OxmlElement("w:shd"))
    tc_pr.append(OxmlElement("w:shd"))
    set_cell_shading(table.cell(0, 0), "F0F6FC")
    assert len(tc_pr.findall(qn("w:shd"))) == 1
