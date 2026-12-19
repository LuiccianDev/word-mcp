"""Tests for the format_tools module."""

from collections.abc import Generator
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

# Assuming format_tools.py is in src/word_mcp/tools
from word_mcp.tools import format_tools


@pytest.fixture  # type: ignore[misc]
def temp_docx_file_with_content(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file with content for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is a test paragraph for formatting.")
    doc.add_table(rows=2, cols=2, style="Table Grid")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_text(temp_docx_file_with_content: str) -> None:
    """Test formatting a range of text in a paragraph."""
    result = await format_tools.format_text(
        temp_docx_file_with_content, 0, 5, 7, bold=True, italic=True
    )
    assert result["status"] == "success"


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_table(temp_docx_file_with_content: str) -> None:
    """Test formatting a table."""
    result = await format_tools.format_table(
        temp_docx_file_with_content, 0, has_header_row=True, border_style="single"
    )
    assert result["status"] == "success"


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize(
    ("style_name", "color_input", "expected_rgb"),
    [
        ("CustomNamedStyle", "Blue", RGBColor(0, 0, 255)),
        ("CustomHexStyle", "#1A2B3C", RGBColor(0x1A, 0x2B, 0x3C)),
    ],
)
async def test_create_custom_style_full_properties(
    temp_docx_file_with_content: str,
    style_name: str,
    color_input: str,
    expected_rgb: RGBColor,
) -> None:
    """Test creating a custom style with all font properties and a base style."""
    result = await format_tools.create_custom_style(
        temp_docx_file_with_content,
        style_name=style_name,
        bold=True,
        italic=True,
        font_size=14,
        font_name="Georgia",
        color=color_input,
        base_style="Normal",
    )

    assert result["status"] == "success"
    assert result["filename"] == temp_docx_file_with_content
    assert result["style_name"] == style_name
    assert result["style_type"] == "PARAGRAPH"
    assert result["font_properties"] == {
        "bold": True,
        "italic": True,
        "size": 14,
        "name": "Georgia",
        "color": color_input,
    }
    assert style_name in result["message"]

    doc = Document(temp_docx_file_with_content)
    persisted = doc.styles[style_name]
    assert persisted.base_style is not None
    assert persisted.base_style.name == "Normal"
    assert persisted.font.bold is True
    assert persisted.font.italic is True
    assert persisted.font.size == Pt(14)
    assert persisted.font.name == "Georgia"
    assert persisted.font.color.rgb == expected_rgb


@pytest.mark.asyncio  # type: ignore[misc]
async def test_create_custom_style_minimal_and_idempotent(
    temp_docx_file_with_content: str,
) -> None:
    """Test creating a minimal custom style and verifying idempotent repeated calls."""
    minimal_result = await format_tools.create_custom_style(
        temp_docx_file_with_content,
        style_name="MinimalStyle",
    )
    assert minimal_result["status"] == "success"
    assert minimal_result["style_name"] == "MinimalStyle"
    assert minimal_result["style_type"] == "PARAGRAPH"
    assert minimal_result["font_properties"] == {}

    doc = Document(temp_docx_file_with_content)
    assert "MinimalStyle" in doc.styles

    first_result = await format_tools.create_custom_style(
        temp_docx_file_with_content,
        style_name="IdempotentStyle",
        bold=True,
        font_size=13,
        font_name="Arial",
        color="red",
    )
    assert first_result["status"] == "success"

    second_result = await format_tools.create_custom_style(
        temp_docx_file_with_content,
        style_name="IdempotentStyle",
        bold=False,
        font_size=9,
        font_name="Courier New",
        color="green",
    )
    assert second_result["status"] == "success"
    assert second_result["style_name"] == "IdempotentStyle"

    reopened = Document(temp_docx_file_with_content)
    persisted = reopened.styles["IdempotentStyle"]
    assert persisted.font.bold is True
    assert persisted.font.size == Pt(13)
    assert persisted.font.name == "Arial"
    assert persisted.font.color.rgb == RGBColor(255, 0, 0)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_table_shading_xml_and_replacement(
    temp_docx_file_with_content: str,
) -> None:
    """Test table cell shading XML generation, validation, bounds, and replacement."""
    shading_matrix = [
        ["#AABBCC", "112233", "#999999"],  # 3rd column is out of bounds for 2x2 table
        ["", "not-hex"],  # empty string and invalid hex should be skipped
        ["#FFFFFF", "#000000"],  # 3rd row is out of bounds for 2x2 table
    ]
    result = await format_tools.format_table(
        temp_docx_file_with_content,
        table_index=0,
        shading=shading_matrix,
    )

    assert result["status"] == "success"
    assert result["table_index"] == 0
    assert result["shading_applied"] is True

    doc = Document(temp_docx_file_with_content)
    table = doc.tables[0]

    cell_00_shds = table.cell(0, 0)._tc.tcPr.findall(qn("w:shd"))
    assert len(cell_00_shds) == 1
    assert cell_00_shds[0].get(qn("w:fill")) == "AABBCC"

    cell_01_shds = table.cell(0, 1)._tc.tcPr.findall(qn("w:shd"))
    assert len(cell_01_shds) == 1
    assert cell_01_shds[0].get(qn("w:fill")) == "112233"

    cell_10_tc_pr = table.cell(1, 0)._tc.tcPr
    assert cell_10_tc_pr is None or cell_10_tc_pr.findall(qn("w:shd")) == []

    cell_11_tc_pr = table.cell(1, 1)._tc.tcPr
    assert cell_11_tc_pr is None or cell_11_tc_pr.findall(qn("w:shd")) == []

    # Re-apply shading to cell (0, 0) and confirm previous w:shd is replaced cleanly.
    replace_result = await format_tools.format_table(
        temp_docx_file_with_content,
        table_index=0,
        shading=[["#FF00AA", "#12345"]],  # invalid 5-char hex on (0, 1) must be ignored
    )
    assert replace_result["status"] == "success"
    assert replace_result["shading_applied"] is True

    reopened = Document(temp_docx_file_with_content)
    reopened_table = reopened.tables[0]

    updated_00_shds = reopened_table.cell(0, 0)._tc.tcPr.findall(qn("w:shd"))
    assert len(updated_00_shds) == 1
    assert updated_00_shds[0].get(qn("w:fill")) == "FF00AA"

    # Cell (0, 1) retains its prior shading because "#12345" fails HEX_COLOR_RE.
    preserved_01_shds = reopened_table.cell(0, 1)._tc.tcPr.findall(qn("w:shd"))
    assert len(preserved_01_shds) == 1
    assert preserved_01_shds[0].get(qn("w:fill")) == "112233"


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize("bad_index", [-1, 1, 99])
async def test_format_table_out_of_range_index(
    temp_docx_file_with_content: str, bad_index: int
) -> None:
    """Test format_table returns a validation error when table_index is out of range."""
    result = await format_tools.format_table(temp_docx_file_with_content, bad_index)
    assert result["status"] == "error"
    assert result["error_type"] == "validation"
    assert "Invalid table index" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_format_table_apply_style_failure(
    temp_docx_file_with_content: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test format_table surfaces DocumentProcessingError when apply_table_style returns False."""

    def _fail_apply(*args: Any, **kwargs: Any) -> bool:
        return False

    monkeypatch.setattr(format_tools, "apply_table_style", _fail_apply)

    result = await format_tools.format_table(
        temp_docx_file_with_content, 0, border_style="single"
    )
    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert "Failed to apply table style" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize(
    ("color_input", "expected_label", "expected_rgb"),
    [
        ("Red", "red", RGBColor(255, 0, 0)),
        ("#1A2B3C", "#1A2B3C", RGBColor(0x1A, 0x2B, 0x3C)),
        ("not-a-color", "default (black)", RGBColor(0, 0, 0)),
    ],
)
async def test_format_text_colors_fonts_and_sibling_preservation(
    tmp_path: Path,
    color_input: str,
    expected_label: str,
    expected_rgb: RGBColor,
) -> None:
    """Test format_text color resolution, font props, and sibling run preservation."""
    file_path = tmp_path / "styled_runs.docx"
    doc = Document()
    para = doc.add_paragraph()
    base_run = para.add_run("Hello styled world!")
    base_run.bold = True
    base_run.italic = True
    base_run.underline = False
    base_run.font.name = "Calibri"
    base_run.font.size = Pt(11)
    base_run.font.color.rgb = RGBColor(0, 128, 0)
    doc.save(file_path)

    result = await format_tools.format_text(
        str(file_path),
        paragraph_index=0,
        start_pos=6,
        end_pos=12,
        underline=True,
        font_size=16,
        font_name="Verdana",
        color=color_input,
    )

    assert result["status"] == "success"
    assert result["paragraph_index"] == 0
    assert result["text_formatted"] == "styled"
    assert result["formatting_applied"] == {
        "underline": True,
        "color": expected_label,
        "font_size": 16,
        "font_name": "Verdana",
    }

    reopened = Document(file_path)
    runs = reopened.paragraphs[0].runs
    assert [r.text for r in runs] == ["Hello ", "styled", " world!"]

    # Prefix and suffix runs must preserve all original formatting.
    for sibling in (runs[0], runs[2]):
        assert sibling.bold is True
        assert sibling.italic is True
        assert sibling.underline is False
        assert sibling.font.name == "Calibri"
        assert sibling.font.size == Pt(11)
        assert sibling.font.color.rgb == RGBColor(0, 128, 0)

    # Target run retains inherited bold/italic and applies new properties.
    target = runs[1]
    assert target.bold is True
    assert target.italic is True
    assert target.underline is True
    assert target.font.name == "Verdana"
    assert target.font.size == Pt(16)
    assert target.font.color.rgb == expected_rgb


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize("bad_para_index", [-1, 1, 50])
async def test_format_text_invalid_paragraph_index(
    temp_docx_file_with_content: str, bad_para_index: int
) -> None:
    """Test format_text returns a validation error for out-of-range paragraph_index."""
    result = await format_tools.format_text(
        temp_docx_file_with_content, bad_para_index, 0, 4, bold=True
    )
    assert result["status"] == "error"
    assert result["error_type"] == "validation"
    assert "out of range" in result["message"]


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize(
    ("start_pos", "end_pos"),
    [
        (-1, 5),
        (5, 5),
        (10, 5),
        (0, 999),
    ],
)
async def test_format_text_invalid_positions(
    temp_docx_file_with_content: str, start_pos: int, end_pos: int
) -> None:
    """Test format_text returns a validation error for invalid start_pos/end_pos ranges."""
    result = await format_tools.format_text(
        temp_docx_file_with_content, 0, start_pos, end_pos, bold=True
    )
    assert result["status"] == "error"
    assert result["error_type"] == "validation"
    assert "Invalid text positions" in result["message"]
