"""Comprehensive tests for strict fail-fast validation across word-mcp tools."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from word_mcp.core.content import core_add_table_of_contents
from word_mcp.core.footnotes import get_format_symbols
from word_mcp.core.protection import core_add_protection_info, hash_password
from word_mcp.core.styles import StyleSettings
from word_mcp.core.tables import apply_table_style
from word_mcp.exception import ValidationError
from word_mcp.tools import (
    batch_tools,
    content_tools,
    footnote_tools,
    format_tools,
    protection_tools,
)


def _create_sample_doc(path: Path) -> str:
    doc = Document()
    doc.add_paragraph("Initial paragraph for testing.")
    table = doc.add_table(rows=2, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "H1"
    table.cell(0, 1).text = "H2"
    table.cell(1, 0).text = "R1C1"
    table.cell(1, 1).text = "R1C2"
    doc.save(path)
    return str(path)


class TestFormatTableValidation:
    """Requirement 1: border_style and shading validation in format_table."""

    @pytest.mark.asyncio
    async def test_invalid_border_style_rejected_without_modifying_file(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "table.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res = await format_tools.format_table(str(doc_path), 0, border_style="dotted")
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "border_style" in res["message"]
        assert "single" in res["message"]
        assert doc_path.read_bytes() == before_bytes

    @pytest.mark.asyncio
    async def test_invalid_shading_color_rejected_without_modifying_file(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "table_shading.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res = await format_tools.format_table(
            str(doc_path), 0, shading=[["#GGG", "123456"]]
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "#GGG" in res["message"]
        assert doc_path.read_bytes() == before_bytes

    @pytest.mark.asyncio
    async def test_border_style_case_normalization_and_shading_applied_accuracy(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "table_valid.docx"
        _create_sample_doc(doc_path)

        # Case-insensitive valid border_style + empty shading cells -> shading_applied=False
        res_empty = await format_tools.format_table(
            str(doc_path), 0, border_style="DOUBLE", shading=[["", ""]]
        )
        assert res_empty["status"] == "success"
        assert res_empty["border_style"] == "double"
        assert res_empty["shading_applied"] is False

        # Valid hex shading -> shading_applied=True and XML w:shd persisted
        res_shaded = await format_tools.format_table(
            str(doc_path), 0, border_style="Thick", shading=[["#AABBCC", ""]]
        )
        assert res_shaded["status"] == "success"
        assert res_shaded["border_style"] == "thick"
        assert res_shaded["shading_applied"] is True

        doc = Document(doc_path)
        shd = doc.tables[0].cell(0, 0)._tc.get_or_add_tcPr().find(qn("w:shd"))
        assert shd is not None
        assert shd.get(qn("w:fill")) == "AABBCC"

    def test_apply_table_style_propagates_validation_error(self) -> None:
        doc = Document()
        table = doc.add_table(rows=1, cols=1)
        with pytest.raises(ValidationError):
            apply_table_style(table, border_style="dashed")
        with pytest.raises(ValidationError):
            apply_table_style(table, shading=[["not-hex"]])


class TestColorValidation:
    """Requirement 2: strict color validation in format_text and StyleSettings.parse_color."""

    @pytest.mark.asyncio
    async def test_format_text_rejects_invalid_color_without_modifying_file(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "color.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        for bad_color in ("not-a-color", "#GGG", "#123", "##FF0000", ""):
            res = await format_tools.format_text(
                str(doc_path), 0, 0, 7, color=bad_color
            )
            assert res["status"] == "error"
            assert res["error_type"] == "validation"
            assert doc_path.read_bytes() == before_bytes

    @pytest.mark.asyncio
    async def test_format_text_accepts_named_and_hex_colors_case_insensitive(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "color_valid.docx"
        _create_sample_doc(doc_path)

        res_named = await format_tools.format_text(str(doc_path), 0, 0, 7, color="BLUE")
        assert res_named["status"] == "success"
        assert res_named["formatting_applied"]["color"] == "blue"

        res_hex = await format_tools.format_text(
            str(doc_path), 0, 8, 17, color="#1a2B3c"
        )
        assert res_hex["status"] == "success"
        doc = Document(doc_path)
        colors = [
            r.font.color.rgb
            for r in doc.paragraphs[0].runs
            if r.font.color and r.font.color.rgb
        ]
        assert RGBColor(0, 0, 255) in colors
        assert RGBColor(0x1A, 0x2B, 0x3C) in colors

    def test_style_settings_parse_color_rejects_invalid(self) -> None:
        settings = StyleSettings()
        assert settings.parse_color(None) == settings.default_color
        assert settings.parse_color("RED") == RGBColor(255, 0, 0)
        assert settings.parse_color("#00ff88") == RGBColor(0, 255, 136)
        assert settings.parse_color("00FF88") == RGBColor(0, 255, 136)
        with pytest.raises(ValidationError):
            settings.parse_color("not-a-color")
        with pytest.raises(ValidationError):
            settings.parse_color("#GGG")
        with pytest.raises(ValidationError):
            settings.parse_color(12345)


class TestCreateCustomStyle:
    """Requirement 3: create_custom_style creates/updates styles in word/styles.xml and validates inputs."""

    @pytest.mark.asyncio
    async def test_create_and_update_custom_style_persists_in_styles_xml(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "styles.docx"
        _create_sample_doc(doc_path)

        res = await format_tools.create_custom_style(
            str(doc_path),
            style_name="BrandCallout",
            bold=True,
            font_size=14,
            font_name="Georgia",
            color="#112233",
            base_style="Normal",
        )
        assert res["status"] == "success"

        doc = Document(doc_path)
        assert "BrandCallout" in doc.styles
        style = doc.styles["BrandCallout"]
        assert style.font.bold is True
        assert style.font.size == Pt(14)
        assert style.font.name == "Georgia"
        assert style.font.color.rgb == RGBColor(0x11, 0x22, 0x33)
        assert style.base_style.name == "Normal"

        with zipfile.ZipFile(doc_path) as zf:
            styles_xml = zf.read("word/styles.xml").decode("utf-8")
        assert "BrandCallout" in styles_xml

        # Update existing style without clobbering untouched properties
        res_update = await format_tools.create_custom_style(
            str(doc_path),
            style_name="BrandCallout",
            italic=True,
            color="red",
        )
        assert res_update["status"] == "success"

        doc_updated = Document(doc_path)
        updated_style = doc_updated.styles["BrandCallout"]
        assert updated_style.font.bold is True
        assert updated_style.font.italic is True
        assert updated_style.font.color.rgb == RGBColor(255, 0, 0)

    @pytest.mark.asyncio
    async def test_create_custom_style_rejects_invalid_base_style_or_color(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "styles_invalid.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res_base = await format_tools.create_custom_style(
            str(doc_path),
            style_name="BadBaseStyle",
            base_style="NonExistentBaseStyle",
        )
        assert res_base["status"] == "error"
        assert res_base["error_type"] == "validation"
        assert doc_path.read_bytes() == before_bytes

        res_color = await format_tools.create_custom_style(
            str(doc_path),
            style_name="BadColorStyle",
            color="not-a-color",
        )
        assert res_color["status"] == "error"
        assert res_color["error_type"] == "validation"
        assert doc_path.read_bytes() == before_bytes


class TestParagraphStyleAndTocValidation:
    """Requirements 4 & 5: paragraph style validation and TOC max_level validation."""

    @pytest.mark.asyncio
    async def test_add_paragraph_rejects_missing_style_without_modifying_file(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "para.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res = await content_tools.add_paragraph(
            str(doc_path), "Hello", style="NoSuchStyle"
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "NoSuchStyle" in res["message"]
        assert doc_path.read_bytes() == before_bytes

    @pytest.mark.asyncio
    async def test_batch_edit_rejects_missing_style_before_applying_earlier_ops(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "batch_edit_style.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res = await content_tools.batch_edit_document(
            str(doc_path),
            operations=[
                {
                    "op": "replace_text",
                    "old_text": "Initial",
                    "new_text": "Modified",
                },
                {
                    "op": "insert_after_paragraph",
                    "paragraph_index": 0,
                    "text": "New line",
                    "style": "GhostStyle",
                },
            ],
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "GhostStyle" in res["message"]
        assert doc_path.read_bytes() == before_bytes

    @pytest.mark.asyncio
    async def test_add_table_of_contents_rejects_out_of_range_max_level(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "toc.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        for bad_level in (0, -5, 10, 99):
            res = await content_tools.add_table_of_contents(
                str(doc_path), max_level=bad_level
            )
            assert res["status"] == "error"
            assert res["error_type"] == "validation"
            assert "max_level" in res["message"]
            assert doc_path.read_bytes() == before_bytes

        doc = Document()
        with pytest.raises(ValidationError):
            core_add_table_of_contents(doc, max_level=99)
        assert len(doc.paragraphs) == 0


class TestFootnoteFormatValidation:
    """Requirement 6: strict numbering_format validation for footnotes."""

    def test_get_format_symbols_valid_and_invalid(self) -> None:
        assert get_format_symbols("1, 2, 3", 3) == ["1", "2", "3"]
        assert get_format_symbols("i, ii, iii", 3) == ["i", "ii", "iii"]
        assert get_format_symbols("a, b, c", 3) == ["a", "b", "c"]
        assert get_format_symbols("*, †, ‡", 3) == ["*", "†", "‡"]

        with pytest.raises(ValidationError) as exc_info:
            get_format_symbols("I, II, III", 3)
        assert "numbering_format" in str(exc_info.value)

    @pytest.mark.asyncio
    async def test_customize_footnote_style_rejects_invalid_format_without_modifying_file(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "footnotes.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res = await footnote_tools.customize_footnote_style(
            str(doc_path), numbering_format="roman"
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "numbering_format" in res["message"]
        assert doc_path.read_bytes() == before_bytes


class TestBatchValidation:
    """Requirement 7: margins, alignment, heading level, and table style validation in batch tools."""

    @pytest.mark.asyncio
    async def test_build_document_rejects_unknown_margin_keys(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "bad_margins.docx"

        res = await batch_tools.build_document(
            filename=str(doc_path),
            margins={"top": 2.0, "unknown_margin": 1.0},
            elements=[{"type": "paragraph", "text": "Hello"}],
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "unknown_margin" in res["message"]
        assert not doc_path.exists()

    @pytest.mark.asyncio
    async def test_build_document_normalizes_alignment_and_rejects_invalid(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        ok_path = tmp_path / "ok_align.docx"

        res_ok = await batch_tools.build_document(
            filename=str(ok_path),
            elements=[
                {"type": "heading", "text": "Title", "level": 1, "alignment": "CENTER"},
                {"type": "paragraph", "text": "Body", "alignment": "Justify"},
            ],
        )
        assert res_ok["status"] == "success"
        doc = Document(ok_path)
        assert doc.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
        assert doc.paragraphs[1].alignment == WD_ALIGN_PARAGRAPH.JUSTIFY

        bad_path = tmp_path / "bad_align.docx"
        res_bad = await batch_tools.build_document(
            filename=str(bad_path),
            elements=[
                {"type": "paragraph", "text": "Body", "alignment": "diagonal"},
            ],
        )
        assert res_bad["status"] == "error"
        assert res_bad["error_type"] == "validation"
        assert not bad_path.exists()

    @pytest.mark.asyncio
    async def test_batch_add_content_rejects_invalid_heading_level_and_table_style(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "batch_existing.docx"
        _create_sample_doc(doc_path)
        before_bytes = doc_path.read_bytes()

        res_level = await batch_tools.batch_add_content(
            filename=str(doc_path),
            elements=[
                {"type": "paragraph", "text": "Valid first"},
                {"type": "heading", "text": "Bad level", "level": 12},
            ],
        )
        assert res_level["status"] == "error"
        assert res_level["error_type"] == "validation"
        assert doc_path.read_bytes() == before_bytes

        res_table_style = await batch_tools.batch_add_content(
            filename=str(doc_path),
            elements=[
                {
                    "type": "table",
                    "headers": ["A", "B"],
                    "rows": [["1", "2"]],
                    "style": "NonExistentTableStyle",
                }
            ],
        )
        assert res_table_style["status"] == "error"
        assert res_table_style["error_type"] == "validation"
        assert "NonExistentTableStyle" in res_table_style["message"]
        assert doc_path.read_bytes() == before_bytes


class TestProtectionMetadataCorruption:
    """Requirement 8: verify_document returns document_processing error on corrupted .protection."""

    @pytest.mark.asyncio
    async def test_verify_document_corrupted_json_returns_processing_error(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "protected.docx"
        _create_sample_doc(doc_path)

        meta_path = tmp_path / "protected.protection"
        meta_path.write_text("{corrupted-json", encoding="utf-8")

        res = await protection_tools.verify_document(str(doc_path))
        assert res["status"] == "error"
        assert res["error_type"] == "document_processing"

    @pytest.mark.asyncio
    async def test_verify_document_invalid_structure_returns_processing_error(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_path = tmp_path / "bad_struct.docx"
        _create_sample_doc(doc_path)

        meta_path = tmp_path / "bad_struct.protection"
        meta_path.write_text(json.dumps({"unexpected": True}), encoding="utf-8")

        res = await protection_tools.verify_document(str(doc_path))
        assert res["status"] == "error"
        assert res["error_type"] == "document_processing"

    @pytest.mark.asyncio
    async def test_verify_document_preserves_success_false_for_unprotected_and_wrong_password(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        unprotected = tmp_path / "plain.docx"
        _create_sample_doc(unprotected)

        res_plain = await protection_tools.verify_document(str(unprotected))
        assert res_plain["status"] == "success"
        assert res_plain["success"] is False

        restricted = tmp_path / "restricted.docx"
        _create_sample_doc(restricted)
        core_add_protection_info(
            str(restricted),
            protection_type="restricted",
            password_hash=hash_password("CorrectPass123"),
            sections=["Sec1"],
        )

        res_wrong = await protection_tools.verify_document(
            str(restricted), password="WrongPassword"
        )
        assert res_wrong["status"] == "success"
        assert res_wrong["success"] is False
        assert res_wrong["message"] == "Incorrect password"
