import os

import pytest
from docx import Document
from docx.shared import Pt, RGBColor

from word_mcp.core.document import core_create_document
from word_mcp.core.styles import StyleSettings, ensure_heading_style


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


def test_ensure_heading_style_level_and_preserve_existing():
    doc = Document()
    doc.styles["Heading 1"].font.name = "Georgia"
    doc.styles["Heading 1"].font.size = Pt(22)
    doc.styles["Heading 2"].font.name = "Verdana"
    doc.styles["Heading 2"].font.size = Pt(19)

    ensure_heading_style(doc, level=1, overwrite_existing=False)

    assert doc.styles["Heading 1"].font.name == "Georgia"
    assert doc.styles["Heading 1"].font.size == Pt(22)
    assert doc.styles["Heading 2"].font.name == "Verdana"
    assert doc.styles["Heading 2"].font.size == Pt(19)

    custom = StyleSettings(font_name="Arial", heading_sizes={1: Pt(28)})
    ensure_heading_style(doc, settings=custom, level=1, overwrite_existing=True)
    assert doc.styles["Heading 1"].font.name == "Arial"
    assert doc.styles["Heading 1"].font.size == Pt(28)
    # Level 2 must remain untouched when level=1 is specified
    assert doc.styles["Heading 2"].font.name == "Verdana"
    assert doc.styles["Heading 2"].font.size == Pt(19)


def test_core_add_heading_preserves_custom_typography_and_fallback(tmp_path):
    from word_mcp.core.content import core_add_heading
    from word_mcp.core.presets import apply_profile_typography, resolve_profile

    filename = str(tmp_path / "custom_headings.docx")
    core_create_document(
        filename,
        style_settings={
            "font_name": "Times New Roman",
            "heading_sizes": {1: Pt(20), 2: Pt(15)},
        },
    )
    doc = Document(filename)
    res = core_add_heading(doc, "Chapter 1", level=1)
    assert res == {"heading_text": "Chapter 1", "heading_level": 1}
    assert doc.styles["Heading 1"].font.name == "Times New Roman"
    assert doc.styles["Heading 1"].font.size == Pt(20)

    # Profile typography should also survive repeated core_add_heading calls
    apply_profile_typography(doc, resolve_profile("apa"))
    core_add_heading(doc, "APA Heading", level=1)
    assert doc.styles["Heading 1"].font.name == "Times New Roman"
    assert doc.styles["Heading 1"].font.size == Pt(12)

    # Fallback to Normal when add_heading raises KeyError
    class _MissingHeadingStyleDoc:
        def __init__(self) -> None:
            self._inner = Document()
            self.styles = self._inner.styles

        def add_heading(self, text: str, level: int = 1):
            raise KeyError(f"Heading {level}")

        def add_paragraph(self, text: str = ""):
            return self._inner.add_paragraph(text)

    fallback_doc = _MissingHeadingStyleDoc()
    fallback_res = core_add_heading(fallback_doc, "Fallback Title", level=10)
    assert fallback_res["fallback_applied"] is True
    assert fallback_doc._inner.paragraphs[0].runs[0].bold is True


if __name__ == "__main__":
    # If running manually
    pytest.main([__file__])
