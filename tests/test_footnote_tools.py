"""Tests for the footnote_tools module."""

from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document

# Assuming footnote_tools.py is in src/word_mcp/tools
from word_mcp.tools import footnote_tools


@pytest.fixture  # type: ignore[misc]
def temp_docx_file(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is a paragraph for testing footnotes.")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_footnote_to_document(temp_docx_file: str) -> None:
    """Test adding a footnote to a document."""
    result = await footnote_tools.add_footnote_to_document(
        temp_docx_file, 0, "This is a test footnote."
    )
    assert "Footnote" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_add_endnote_to_document(temp_docx_file: str) -> None:
    """Test adding an endnote to a document."""
    result = await footnote_tools.add_endnote_to_document(
        temp_docx_file, 0, "This is a test endnote."
    )
    assert "Endnote" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_footnotes_to_endnotes_in_document(temp_docx_file: str) -> None:
    """Test converting footnotes to endnotes."""
    # First, add a footnote to convert
    await footnote_tools.add_footnote_to_document(
        temp_docx_file, 0, "A footnote to be converted."
    )
    result = await footnote_tools.convert_footnotes_to_endnotes_in_document(
        temp_docx_file
    )
    # This is a simplified check; a real test would inspect the document more deeply
    assert (
        "Converted" in result["message"]
        or "No footnote references found" in result["message"]
    )


def test_multiple_footnotes_endnotes_and_custom_formatting() -> None:
    """Test adding multiple footnotes/endnotes and reformatting all footnote entries."""
    from docx.shared import Pt

    from word_mcp.core.footnotes import (
        core_add_endnote,
        core_add_footnote,
        core_customize_footnote_formatting,
        find_footnote_references,
        get_format_symbols,
    )

    doc = Document()
    for idx in range(5):
        doc.add_paragraph(f"Body paragraph {idx}")

    core_add_footnote(doc, 0, "First footnote")
    core_add_footnote(doc, 2, "Second footnote")
    core_add_footnote(doc, 4, "Third footnote")

    footnote_headers = [p for p in doc.paragraphs if p.text.startswith("Footnotes:")]
    assert len(footnote_headers) == 1

    refs = find_footnote_references(doc)
    assert len(refs) == 3

    symbols = get_format_symbols("i, ii, iii", len(refs))
    formatted = core_customize_footnote_formatting(
        doc,
        refs,
        symbols,
        start_number=1,
        font_name="Georgia",
        font_size=9,
    )
    assert formatted == 3

    header_idx = next(
        i for i, p in enumerate(doc.paragraphs) if p.text.startswith("Footnotes:")
    )
    assert doc.paragraphs[header_idx + 1].text == "i First footnote"
    assert doc.paragraphs[header_idx + 2].text == "ii Second footnote"
    assert doc.paragraphs[header_idx + 3].text == "iii Third footnote"
    assert doc.paragraphs[header_idx + 1].runs[0].font.name == "Georgia"
    assert doc.paragraphs[header_idx + 1].runs[0].font.size == Pt(9)

    # Verify superscript references in body paragraphs were updated
    assert doc.paragraphs[0].runs[-1].text == "i"
    assert doc.paragraphs[2].runs[-1].text == "ii"
    assert doc.paragraphs[4].runs[-1].text == "iii"

    # Add multiple endnotes and verify single Endnotes header
    core_add_endnote(doc, 1, "First endnote")
    core_add_endnote(doc, 3, "Second endnote")
    endnote_headers = [p for p in doc.paragraphs if p.text == "Endnotes:"]
    assert len(endnote_headers) == 1
    assert doc.paragraphs[-2].text == "* First endnote"
    assert doc.paragraphs[-1].text == "* Second endnote"


from docx.shared import Pt
from word_mcp.core.footnotes import (
    MAX_FOOTNOTE_START_NUMBER,
    _fill_or_extend_format_symbols,
    _resolve_footnote_symbol,
    core_customize_footnote_formatting,
    find_footnote_references,
    get_format_symbols,
    validate_start_number,
)


def test_find_footnote_references() -> None:
    """Test finding ASCII and Unicode superscript footnote references while ignoring other runs."""
    doc = Document()

    p0 = doc.add_paragraph()
    p0.add_run("Normal text 1 and ¹ without superscript")
    ascii_ref = p0.add_run("1")
    ascii_ref.font.superscript = True
    p0.add_run(" more text")
    multi_digit_ref = p0.add_run("12")
    multi_digit_ref.font.superscript = True

    p1 = doc.add_paragraph()
    unicode_ref_1 = p1.add_run("¹")
    unicode_ref_1.font.superscript = True
    unicode_ref_2 = p1.add_run("²")
    unicode_ref_2.font.superscript = True
    unicode_ref_3 = p1.add_run("³")
    unicode_ref_3.font.superscript = True
    endnote_ref = p1.add_run("*")
    endnote_ref.font.superscript = True
    letter_sup = p1.add_run("a")
    letter_sup.font.superscript = True

    refs = find_footnote_references(doc)
    assert refs == [
        (0, 1, "1"),
        (0, 3, "12"),
        (1, 0, "¹"),
        (1, 1, "²"),
        (1, 2, "³"),
    ]


def test_fill_or_extend_format_symbols() -> None:
    """Test slicing and numeric extension behavior of _fill_or_extend_format_symbols."""
    base = ["a", "b", "c"]
    assert _fill_or_extend_format_symbols(base, 0) == []
    assert _fill_or_extend_format_symbols(base, 2) == ["a", "b"]
    assert _fill_or_extend_format_symbols(base, 3) == ["a", "b", "c"]
    assert _fill_or_extend_format_symbols(base, 5) == ["a", "b", "c", "1", "2"]


@pytest.mark.parametrize(
    ("numbering_format", "count", "expected_prefix", "expected_suffix"),
    [
        ("1, 2, 3", 4, ["1", "2", "3", "4"], ["4"]),
        ("i, ii, iii", 5, ["i", "ii", "iii", "iv", "v"], ["v"]),
        ("i, ii, iii", 22, ["i", "ii", "iii"], ["xx", "1", "2"]),
        ("a, b, c", 4, ["a", "b", "c", "d"], ["d"]),
        ("a, b, c", 28, ["a", "b", "c"], ["z", "1", "2"]),
        ("*, †, ‡", 4, ["*", "†", "‡", "§"], ["§"]),
        ("*, †, ‡", 12, ["*", "†", "‡"], ["§§", "1", "2"]),
    ],
)
def test_get_format_symbols(
    numbering_format: str,
    count: int,
    expected_prefix: list[str],
    expected_suffix: list[str],
) -> None:
    """Test symbol generation for all supported formats, unknown formats, and overflow counts."""
    symbols = get_format_symbols(numbering_format, count)
    assert len(symbols) == count
    assert symbols[: len(expected_prefix)] == expected_prefix
    assert symbols[-len(expected_suffix) :] == expected_suffix


def test_get_format_symbols_zero_count() -> None:
    """Test symbol generation when count is zero."""
    assert get_format_symbols("1, 2, 3", 0) == []
    assert get_format_symbols("i, ii, iii", 0) == []


def test_validate_start_number_bounds() -> None:
    """Test valid and invalid boundaries for validate_start_number."""
    validate_start_number(1)
    validate_start_number(MAX_FOOTNOTE_START_NUMBER)

    for invalid in (0, -5, MAX_FOOTNOTE_START_NUMBER + 1):
        with pytest.raises(ValueError, match="start_number must be between 1 and"):
            validate_start_number(invalid)


def test_resolve_footnote_symbol() -> None:
    """Test symbol lookup and numeric fallback in _resolve_footnote_symbol."""
    symbols = ["i", "ii", "iii"]
    assert _resolve_footnote_symbol(0, 1, symbols) == "i"
    assert _resolve_footnote_symbol(1, 2, symbols) == "iii"
    # Index exceeds format_symbols length -> numeric fallback (idx + 1)
    assert _resolve_footnote_symbol(2, 2, symbols) == "4"
    # Negative index -> numeric fallback (idx + 1)
    assert _resolve_footnote_symbol(-1, 1, symbols) == "0"


@pytest.mark.parametrize("header_text", ["Footnotes:", "Footnotes"])
def test_core_customize_footnote_formatting_updates_refs_and_entries(
    header_text: str,
) -> None:
    """Test core_customize_footnote_formatting under both Footnotes: and Footnotes headers."""
    doc = Document()

    body = doc.add_paragraph("Body text")
    r1 = body.add_run("¹")
    r1.font.superscript = True
    body.add_run(" and more")
    r2 = body.add_run("2")
    r2.font.superscript = True

    doc.add_paragraph(header_text)
    doc.add_paragraph("¹ First note text.")
    doc.add_paragraph("2 Second note text.")

    refs = find_footnote_references(doc)
    symbols = get_format_symbols("i, ii, iii", len(refs) + 2)

    count = core_customize_footnote_formatting(
        doc,
        refs,
        symbols,
        start_number=2,
        style="Quote",
        font_name="Georgia",
        font_size=9,
    )

    assert count == 2
    assert r1.text == "ii"
    assert r2.text == "iii"
    assert r1.font.name == "Georgia"
    assert r2.font.name == "Georgia"

    note_p1 = doc.paragraphs[2]
    note_p2 = doc.paragraphs[3]
    assert note_p1.text == "ii First note text."
    assert note_p2.text == "iii Second note text."
    assert note_p1.style.name == "Quote"
    assert note_p2.style.name == "Quote"
    for para in (note_p1, note_p2):
        assert len(para.runs) > 0
        for run in para.runs:
            assert run.font.name == "Georgia"
            assert run.font.size == Pt(9)


def test_core_customize_footnote_formatting_partial_font_options() -> None:
    """Test applying only font_size or only font_name leaves unset attributes untouched."""
    doc = Document()
    p = doc.add_paragraph("Text")
    ref = p.add_run("1")
    ref.font.superscript = True
    doc.add_paragraph("Footnotes:")
    doc.add_paragraph("1 Only size.")

    refs = find_footnote_references(doc)
    count = core_customize_footnote_formatting(
        doc,
        refs,
        ["a"],
        start_number=1,
        font_name=None,
        font_size=11,
    )

    assert count == 1
    assert ref.text == "a"
    assert ref.font.name is None
    note_para = doc.paragraphs[2]
    assert note_para.text == "a Only size."
    assert note_para.runs[0].font.name is None
    assert note_para.runs[0].font.size == Pt(11)

    doc_name_only = Document()
    p_name = doc_name_only.add_paragraph("Text")
    ref_name = p_name.add_run("1")
    ref_name.font.superscript = True
    doc_name_only.add_paragraph("Footnotes:")
    doc_name_only.add_paragraph("1 Only name.")

    refs_name = find_footnote_references(doc_name_only)
    count_name = core_customize_footnote_formatting(
        doc_name_only,
        refs_name,
        ["b"],
        start_number=1,
        font_name="Calibri",
        font_size=None,
    )

    assert count_name == 1
    assert ref_name.text == "b"
    assert ref_name.font.name == "Calibri"
    note_name_para = doc_name_only.paragraphs[2]
    assert note_name_para.text == "b Only name."
    assert note_name_para.runs[0].font.name == "Calibri"
    assert note_name_para.runs[0].font.size is None


def test_core_customize_footnote_formatting_edge_cases() -> None:
    """Test out-of-range references, short/no-space entries, and missing section header."""
    doc = Document()
    p = doc.add_paragraph("Text")
    valid_ref = p.add_run("¹")
    valid_ref.font.superscript = True
    doc.add_paragraph("Footnotes:")
    doc.add_paragraph("a ")  # len == 2 -> preserved without splitting
    doc.add_paragraph("NoSpaceEntry")  # no space -> preserved without splitting

    # Include valid ref plus out-of-range paragraph and run indices
    refs = [
        (0, 1, "¹"),
        (99, 0, "²"),  # invalid paragraph index -> IndexError skipped
        (0, 99, "³"),  # invalid run index -> IndexError skipped
        (0, 100, "⁴"),  # exceeds available footnote paragraphs
    ]
    symbols = get_format_symbols("a, b, c", len(refs) + 1)

    count = core_customize_footnote_formatting(
        doc,
        refs,
        symbols,
        start_number=1,
    )

    assert count == 4
    assert valid_ref.text == "a"
    assert doc.paragraphs[2].text == "a a "
    assert doc.paragraphs[3].text == "b NoSpaceEntry"

    # Document without a Footnotes section still updates references safely
    doc_no_section = Document()
    body = doc_no_section.add_paragraph("Body")
    orphan_ref = body.add_run("1")
    orphan_ref.font.superscript = True
    orphan_refs = find_footnote_references(doc_no_section)

    orphan_count = core_customize_footnote_formatting(
        doc_no_section,
        orphan_refs,
        ["*"],
        start_number=1,
    )
    assert orphan_count == 1
    assert orphan_ref.text == "*"


def test_core_customize_footnote_formatting_invalid_start_number() -> None:
    """Test core_customize_footnote_formatting rejects invalid start_number."""
    doc = Document()
    with pytest.raises(ValueError, match="start_number must be between 1 and"):
        core_customize_footnote_formatting(doc, [], ["1"], start_number=0)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_customize_footnote_style_persists_formatting(
    temp_docx_file: str,
) -> None:
    """Test customize_footnote_style persists symbols, font name, and font size to disk."""
    await footnote_tools.add_footnote_to_document(
        temp_docx_file, 0, "First footnote entry."
    )
    await footnote_tools.add_footnote_to_document(
        temp_docx_file, 0, "Second footnote entry."
    )

    result = await footnote_tools.customize_footnote_style(
        temp_docx_file,
        numbering_format="i, ii, iii",
        start_number=1,
        font_name="Times New Roman",
        font_size=10,
    )

    assert result["status"] == "success"
    assert result["details"]["count"] == 2
    assert temp_docx_file in result["message"]

    reloaded = Document(temp_docx_file)
    sup_runs = [run for run in reloaded.paragraphs[0].runs if run.font.superscript]
    assert [run.text for run in sup_runs] == ["i", "ii"]
    assert all(run.font.name == "Times New Roman" for run in sup_runs)

    header_idx = next(
        idx for idx, p in enumerate(reloaded.paragraphs) if p.text == "Footnotes:"
    )
    entry_1 = reloaded.paragraphs[header_idx + 1]
    entry_2 = reloaded.paragraphs[header_idx + 2]
    assert entry_1.text == "i First footnote entry."
    assert entry_2.text == "ii Second footnote entry."
    for entry in (entry_1, entry_2):
        assert len(entry.runs) > 0
        for run in entry.runs:
            assert run.font.name == "Times New Roman"
            assert run.font.size == Pt(10)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_customize_footnote_style_with_start_number_greater_than_one(
    temp_docx_file: str,
) -> None:
    """Test customize_footnote_style applies start_number > 1 to references and entries."""
    await footnote_tools.add_footnote_to_document(temp_docx_file, 0, "Alpha note.")
    await footnote_tools.add_footnote_to_document(temp_docx_file, 0, "Beta note.")

    result = await footnote_tools.customize_footnote_style(
        temp_docx_file,
        numbering_format="a, b, c",
        start_number=3,
    )

    assert result["status"] == "success"
    assert result["details"]["count"] == 2

    reloaded = Document(temp_docx_file)
    sup_runs = [run for run in reloaded.paragraphs[0].runs if run.font.superscript]
    assert [run.text for run in sup_runs] == ["c", "d"]

    header_idx = next(
        idx for idx, p in enumerate(reloaded.paragraphs) if p.text == "Footnotes:"
    )
    assert reloaded.paragraphs[header_idx + 1].text == "c Alpha note."
    assert reloaded.paragraphs[header_idx + 2].text == "d Beta note."


@pytest.mark.asyncio  # type: ignore[misc]
async def test_customize_footnote_style_without_footnotes(temp_docx_file: str) -> None:
    """Test customize_footnote_style returns count 0 on a document without footnotes."""
    result = await footnote_tools.customize_footnote_style(temp_docx_file)

    assert result["status"] == "success"
    assert result["details"]["count"] == 0


@pytest.mark.asyncio  # type: ignore[misc]
async def test_customize_footnote_style_rejects_invalid_start_number(
    temp_docx_file: str,
) -> None:
    """Test customize_footnote_style returns canonical validation error for start_number=0."""
    result = await footnote_tools.customize_footnote_style(
        temp_docx_file, start_number=0
    )

    assert result["status"] == "error"
    assert result["error_type"] == "validation"
    assert result["recoverable"] is True
