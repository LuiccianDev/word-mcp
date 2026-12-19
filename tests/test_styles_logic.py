import os

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from word_mcp.core.document import core_create_document
from word_mcp.core.styles import (
    FontProperties,
    StyleSettings,
    create_style,
    ensure_heading_style,
)


def test_style_settings_defaults():
    settings = StyleSettings()
    assert settings.font_name == "Calibri"
    assert settings.get_heading_size(1) == Pt(16)
    assert settings.get_heading_size(2) == Pt(14)
    assert settings.get_heading_size(3) == Pt(12)


def test_style_settings_overrides():
    custom_headings = {1: Pt(24), 2: Pt(20)}
    custom_colors = {"brand": RGBColor(10, 20, 30)}
    settings = StyleSettings(
        font_name="Arial",
        font_size=Pt(12),
        heading_sizes=custom_headings,
        colors=custom_colors,
    )
    assert settings.font_name == "Arial"
    assert settings.get_heading_size(1) == Pt(24)
    assert settings.get_heading_size(2) == Pt(20)
    assert settings.get_heading_size(3) == Pt(12)  # Default fallback
    assert settings.parse_color("brand") == RGBColor(10, 20, 30)


def test_ensure_heading_style():
    doc = Document()
    custom_size = Pt(33)
    custom_settings = StyleSettings(heading_sizes={1: custom_size})

    ensure_heading_style(doc, settings=custom_settings)

    style = doc.styles["Heading 1"]
    assert style.font.size == custom_size

    style2 = doc.styles["Heading 2"]
    assert style2.font.size == Pt(14)  # Default from StyleSettings


def test_core_create_document_with_custom_styles(tmp_path):
    filename = str(tmp_path / "test_custom_styles.docx")
    custom_settings = {
        "font_name": "Times New Roman",
        "heading_sizes": {1: Pt(18), 2: Pt(16)},
    }

    core_create_document(filename, style_settings=custom_settings)

    assert os.path.exists(filename)
    doc = Document(filename)

    h1_style = doc.styles["Heading 1"]
    assert h1_style.font.name == "Times New Roman"
    assert h1_style.font.size == Pt(18)

    h2_style = doc.styles["Heading 2"]
    assert h2_style.font.size == Pt(16)


def test_style_settings_parse_color_variants():
    default_rgb = RGBColor(1, 2, 3)
    settings = StyleSettings(
        colors={"brand": RGBColor(10, 20, 30)},
        default_color=default_rgb,
    )

    assert settings.parse_color(None) == default_rgb

    direct_rgb = RGBColor(40, 50, 60)
    assert settings.parse_color(direct_rgb) is direct_rgb

    # Case-insensitive lookup for built-in and custom registered colors
    assert settings.parse_color("RED") == RGBColor(255, 0, 0)
    assert settings.parse_color("Blue") == RGBColor(0, 0, 255)
    assert settings.parse_color("BRAND") == RGBColor(10, 20, 30)

    # Hex strings with and without leading '#'
    assert settings.parse_color("#1A2B3C") == RGBColor(0x1A, 0x2B, 0x3C)
    assert settings.parse_color("abcdef") == RGBColor(0xAB, 0xCD, 0xEF)

    # Invalid strings and unsupported types fall back to default_color
    assert settings.parse_color("not-a-color") == default_rgb
    assert settings.parse_color("#GGGGGG") == default_rgb
    assert settings.parse_color("#12") == default_rgb
    assert settings.parse_color(12345) == default_rgb


def test_font_properties_init_defaults_and_overrides():
    default_props = FontProperties()
    assert default_props.name == "Calibri"
    assert default_props.size == Pt(11)
    assert default_props.bold is False
    assert default_props.italic is False
    assert default_props.color == RGBColor(0, 0, 0)

    custom_settings = StyleSettings(
        font_name="Georgia",
        font_size=Pt(12),
        colors={"accent": RGBColor(12, 34, 56)},
        default_color=RGBColor(9, 9, 9),
    )

    numeric_int_props = FontProperties(
        size=15,
        bold=True,
        italic=True,
        color="ACCENT",
        settings=custom_settings,
    )
    assert numeric_int_props.name == "Georgia"
    assert numeric_int_props.size == Pt(15)
    assert numeric_int_props.bold is True
    assert numeric_int_props.italic is True
    assert numeric_int_props.color == RGBColor(12, 34, 56)

    numeric_float_props = FontProperties(size=10.5, color="#FF8800")
    assert numeric_float_props.size == Pt(10.5)
    assert numeric_float_props.color == RGBColor(0xFF, 0x88, 0x00)

    direct_length = Pt(18)
    length_props = FontProperties(
        name="Arial",
        size=direct_length,
        color=RGBColor(100, 110, 120),
        settings=custom_settings,
    )
    assert length_props.name == "Arial"
    assert length_props.size == direct_length
    assert length_props.color == RGBColor(100, 110, 120)


def test_create_style_with_base_font_and_paragraph_props():
    doc = Document()
    created = create_style(
        doc,
        style_name="ExecutiveCallout",
        style_type=WD_STYLE_TYPE.PARAGRAPH,
        base_style="Normal",
        font_props={
            "name": "Georgia",
            "size": 14,
            "bold": True,
            "italic": True,
            "color": "#224466",
        },
        paragraph_props={
            "alignment": WD_ALIGN_PARAGRAPH.CENTER,
            "spacing": 1.5,
            "space_before": Pt(6),
            "space_after": Pt(12),
        },
    )

    assert created.name == "ExecutiveCallout"
    assert created.base_style is not None
    assert created.base_style.name == "Normal"
    assert created.font.name == "Georgia"
    assert created.font.size == Pt(14)
    assert created.font.bold is True
    assert created.font.italic is True
    assert created.font.color.rgb == RGBColor(0x22, 0x44, 0x66)
    assert created.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert created.paragraph_format.line_spacing == 1.5
    assert created.paragraph_format.space_before == Pt(6)
    assert created.paragraph_format.space_after == Pt(12)


def test_create_style_idempotent_and_missing_base_style():
    doc = Document()

    first = create_style(
        doc,
        style_name="StableStyle",
        style_type=WD_STYLE_TYPE.PARAGRAPH,
        font_props={"name": "Arial", "size": 12, "bold": True, "color": "blue"},
    )
    second = create_style(
        doc,
        style_name="StableStyle",
        style_type=WD_STYLE_TYPE.PARAGRAPH,
        font_props={"name": "Courier New", "size": 9, "bold": False, "color": "red"},
    )

    assert second.style_id == first.style_id
    assert second.font.name == "Arial"
    assert second.font.size == Pt(12)
    assert second.font.bold is True
    assert second.font.color.rgb == RGBColor(0, 0, 255)

    # Non-existent base_style should be ignored without raising
    orphan = create_style(
        doc,
        style_name="NoBaseStyle",
        style_type=WD_STYLE_TYPE.PARAGRAPH,
        base_style="DefinitelyMissingBaseStyle",
        font_props={"name": "Verdana", "size": 10},
    )
    assert orphan.name == "NoBaseStyle"
    assert orphan.base_style is None
    assert orphan.font.name == "Verdana"
    assert orphan.font.size == Pt(10)


if __name__ == "__main__":
    # If running manually
    pytest.main([__file__])
