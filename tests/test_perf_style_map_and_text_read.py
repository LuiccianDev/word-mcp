"""Tests for per-document style map caching and single-read text extraction."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.styles.styles import Styles
from docx.text.paragraph import Paragraph

from word_mcp.core.document import (
    _heading_level,
    core_get_paragraph_text,
    core_merge_documents,
    core_read_range,
)
from word_mcp.utils.document_utils import (
    build_paragraph_style_map,
    core_extract_document_text,
    core_get_document_structure,
    resolve_paragraph_style_name,
)


def test_build_and_resolve_paragraph_style_map_fallbacks() -> None:
    """Missing, unknown, or non-paragraph styleIds must fall back to default style."""
    doc = Document()
    doc.styles.add_style("CustomCharStyle", WD_STYLE_TYPE.CHARACTER)
    p_default = doc.add_paragraph("Default body")
    p_heading = doc.add_heading("Main Title", level=2)
    p_unknown = doc.add_paragraph("Unknown style")
    p_unknown._p.style = "NonExistentStyleId"
    p_char = doc.add_paragraph("Char style ref")
    p_char._p.style = "CustomCharStyle"

    style_map, default_name = build_paragraph_style_map(doc)
    assert default_name == "Normal"
    assert resolve_paragraph_style_name(p_default, style_map, default_name) == "Normal"
    assert (
        resolve_paragraph_style_name(p_heading, style_map, default_name) == "Heading 2"
    )
    assert resolve_paragraph_style_name(p_unknown, style_map, default_name) == "Normal"
    assert resolve_paragraph_style_name(p_char, style_map, default_name) == "Normal"


def test_core_extract_document_text_reads_paragraph_text_once(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """core_extract_document_text must evaluate Paragraph.text once per paragraph/cell."""
    doc = Document()
    doc.add_paragraph("First body paragraph")
    doc.add_paragraph("   ")
    doc.add_paragraph("Second body paragraph")
    table = doc.add_table(rows=1, cols=2)
    table.rows[0].cells[0].text = "Cell A"
    table.rows[0].cells[1].text = ""

    orig_text_prop = Paragraph.text
    calls = 0

    def counting_text_get(self: Paragraph) -> str:
        nonlocal calls
        calls += 1
        return orig_text_prop.fget(self)  # type: ignore[misc]

    monkeypatch.setattr(Paragraph, "text", property(counting_text_get))

    result = core_extract_document_text(doc)
    assert result["status"] == "success"
    assert result["text"] == "First body paragraph\nSecond body paragraph\nCell A"
    # 3 body paragraphs + 2 cell paragraphs = 5 total Paragraph.text reads.
    assert calls == 5


def test_core_get_document_structure_single_text_read_and_zero_paragraph_style_calls(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """core_get_document_structure reads text once per paragraph and avoids Paragraph.style."""
    doc = Document()
    doc.add_heading("Chapter 1", level=1)
    doc.add_paragraph("   ")
    long_text = "A" * 120
    doc.add_paragraph(long_text)
    unknown_p = doc.add_paragraph("Fallback paragraph")
    unknown_p._p.style = "MissingStyleId"

    orig_text_prop = Paragraph.text
    text_calls = 0

    def counting_text_get(self: Paragraph) -> str:
        nonlocal text_calls
        text_calls += 1
        return orig_text_prop.fget(self)  # type: ignore[misc]

    def fail_style_get(self: Paragraph) -> Any:
        raise AssertionError("Paragraph.style should not be called in loop")

    monkeypatch.setattr(Paragraph, "text", property(counting_text_get))
    monkeypatch.setattr(Paragraph, "style", property(fail_style_get))

    structure = core_get_document_structure(doc)
    assert text_calls == 4
    assert len(structure["paragraphs"]) == 3
    assert structure["paragraphs"][0] == {
        "index": 0,
        "text": "Chapter 1",
        "style": "Heading 1",
    }
    assert structure["paragraphs"][1] == {
        "index": 2,
        "text": ("A" * 100) + "...",
        "style": "Normal",
    }
    assert structure["paragraphs"][2] == {
        "index": 3,
        "text": "Fallback paragraph",
        "style": "Normal",
    }


def test_core_read_range_uses_shared_style_map_and_detects_all_heading_levels(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """core_read_range resolves headings 1-9 and truncates without calling Paragraph.style."""
    doc = Document()
    for level in range(1, 10):
        doc.add_heading(f"Level {level} Title", level=level)
        doc.add_paragraph(f"Body under level {level}")
    doc.add_heading("Next Top Section", level=1)
    doc.add_paragraph("Outside target section")

    # Verify _heading_level works for levels 1..9 with shared style map.
    style_map, default_name = build_paragraph_style_map(doc)
    for level in range(1, 10):
        heading_para = doc.paragraphs[(level - 1) * 2]
        assert _heading_level(heading_para, style_map, default_name) == level

    def fail_style_get(self: Paragraph) -> Any:
        raise AssertionError("Paragraph.style should not be called in core_read_range")

    monkeypatch.setattr(Paragraph, "style", property(fail_style_get))

    res = core_read_range(doc, section_heading="Level 1 Title", max_chars=4000)
    assert res["section_found"] is True
    assert res["truncated"] is False
    # Includes Level 1 through Level 9 headings + bodies (18 paragraphs), stops at Next Top Section.
    assert res["returned_count"] == 18
    assert res["paragraphs"][0]["style"] == "Heading 1"
    assert res["paragraphs"][-2]["style"] == "Heading 9"

    # Verify max_chars truncation still works identically.
    trunc = core_read_range(doc, section_heading="Level 1 Title", max_chars=45)
    assert trunc["section_found"] is True
    assert trunc["truncated"] is True
    assert trunc["next_index"] == trunc["returned_count"]


def test_core_merge_documents_preserves_styles_without_per_paragraph_lookups(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """core_merge_documents preserves styles without invoking Paragraph.style or Styles.__contains__."""
    src1 = tmp_path / "src1.docx"
    d1 = Document()
    d1.styles.add_style("CustomOnlyInSource", WD_STYLE_TYPE.PARAGRAPH)
    h = d1.add_heading("Merged Heading", level=1)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_custom = d1.add_paragraph("Custom style paragraph")
    p_custom.style = "CustomOnlyInSource"
    p_runs = d1.add_paragraph()
    bold_run = p_runs.add_run("Bold text")
    bold_run.bold = True
    d1.save(src1)

    src2 = tmp_path / "src2.docx"
    d2 = Document()
    d2.add_heading("Second Doc Heading", level=2)
    d2.add_paragraph("Second doc body")
    d2.save(src2)

    orig_style_prop = Paragraph.style
    orig_contains = Styles.__contains__

    def fail_style_get(self: Paragraph) -> Any:
        raise AssertionError("Paragraph.style should not be called during merge")

    def fail_styles_contains(self: Styles, name: Any) -> bool:
        raise AssertionError("Styles.__contains__ should not be called during merge")

    monkeypatch.setattr(
        Paragraph, "style", property(fail_style_get, orig_style_prop.fset)
    )
    monkeypatch.setattr(Styles, "__contains__", fail_styles_contains)

    target = tmp_path / "merged.docx"
    core_merge_documents(str(target), [str(src1), str(src2)], add_page_breaks=False)

    # Restore properties before inspecting merged output.
    monkeypatch.setattr(Paragraph, "style", orig_style_prop)
    monkeypatch.setattr(Styles, "__contains__", orig_contains)

    merged = Document(target)
    texts_and_styles = [
        (p.text, p.style.name if p.style else None) for p in merged.paragraphs
    ]
    assert texts_and_styles == [
        ("Merged Heading", "Heading 1"),
        ("Custom style paragraph", "Normal"),
        ("Bold text", "Normal"),
        ("Second Doc Heading", "Heading 2"),
        ("Second doc body", "Normal"),
    ]
    assert merged.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert merged.paragraphs[2].runs[0].bold is True


def test_core_get_paragraph_text_evaluates_style_once(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """core_get_paragraph_text must evaluate Paragraph.style once and preserve fields."""
    doc = Document()
    doc.add_heading("Intro Heading", level=1)
    doc.add_paragraph("Regular body")

    orig_style_prop = Paragraph.style
    style_calls = 0

    def counting_style_get(self: Paragraph) -> Any:
        nonlocal style_calls
        style_calls += 1
        return orig_style_prop.fget(self)  # type: ignore[misc]

    monkeypatch.setattr(Paragraph, "style", property(counting_style_get))

    res_heading = core_get_paragraph_text(doc, 0)
    assert style_calls == 1
    assert res_heading == {
        "index": 0,
        "text": "Intro Heading",
        "style": "Heading 1",
        "is_heading": True,
    }

    style_calls = 0
    res_body = core_get_paragraph_text(doc, 1)
    assert style_calls == 1
    assert res_body == {
        "index": 1,
        "text": "Regular body",
        "style": "Normal",
        "is_heading": False,
    }
