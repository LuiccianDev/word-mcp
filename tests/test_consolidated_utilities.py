"""Unit and regression tests for consolidated color, run formatting, atomic copy,
extension normalization, header/footer, and exception utilities."""

from __future__ import annotations

import os
import stat
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from word_mcp.core.formatting import core_format_text
from word_mcp.core.headers_footers import (
    core_set_section_footer,
    core_set_section_header,
)
from word_mcp.core.styles import (
    DEFAULT_SETTINGS,
    FontProperties,
    StyleSettings,
    apply_run_formatting,
    copy_run_formatting,
)
from word_mcp.core.tables import apply_table_style
from word_mcp.exception.exception_core import (
    ConfigurationError,
    ContextualFileNotFoundError,
    DocumentProcessingError,
    FileOperationError,
    SecurityError,
    StyleError,
    ValidationError,
    _ContextualErrorMixin,
)
from word_mcp.tools import format_tools
from word_mcp.utils.document_utils import (
    create_document_copy,
    ensure_docx_extension,
    normalize_extension,
)
from word_mcp.validation.document_validators import _normalize_extension


class TestColorConsolidation:
    """Verify StyleSettings centralizes color parsing across styles, formatting, and tables."""

    def test_style_settings_resolve_and_hex_methods(self) -> None:
        settings = StyleSettings()

        assert settings.resolve_color("red") == (RGBColor(255, 0, 0), "red")
        assert settings.resolve_color("  GRAY ") == (RGBColor(128, 128, 128), "gray")
        assert settings.resolve_color("#aabbcc") == (
            RGBColor(0xAA, 0xBB, 0xCC),
            "#aabbcc",
        )
        assert settings.resolve_color("112233") == (
            RGBColor(0x11, 0x22, 0x33),
            "112233",
        )
        assert settings.resolve_color(RGBColor(1, 2, 3)) == (
            RGBColor(1, 2, 3),
            "010203",
        )
        assert settings.resolve_color("not-a-color") == (
            RGBColor(0, 0, 0),
            "default (black)",
        )
        assert settings.resolve_color(None) == (RGBColor(0, 0, 0), "default (black)")

        assert settings.parse_color_hex("red") == "FF0000"
        assert settings.parse_color_hex("gray") == "808080"
        assert settings.parse_color_hex("#aabbcc") == "AABBCC"
        assert settings.parse_color_hex("112233") == "112233"
        assert settings.parse_color_hex(RGBColor(10, 20, 30)) == "0A141E"
        assert settings.parse_color_hex("not-a-color") is None
        assert settings.parse_color_hex("#123") is None
        assert settings.parse_color_hex(" 10203") is None
        assert settings.parse_color_hex("") is None
        assert settings.parse_color_hex(None) is None

    @pytest.mark.parametrize(
        "raw_color",
        ["red", "GRAY", "#aabbcc", "112233", "invalid-color"],
    )
    def test_core_format_text_and_font_properties_match(self, raw_color: str) -> None:
        doc = Document()
        doc.add_paragraph("Hello world")
        core_format_text(doc, 0, 0, 5, color=raw_color)

        formatted_rgb = doc.paragraphs[0].runs[0].font.color.rgb
        font_props = FontProperties(color=raw_color, settings=DEFAULT_SETTINGS)
        assert formatted_rgb == font_props.color

    @pytest.mark.asyncio
    async def test_format_table_shading_supports_named_hex_and_skips_invalid(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        file_path = tmp_path / "shaded_table.docx"
        doc = Document()
        doc.add_table(rows=2, cols=3, style="Table Grid")
        doc.save(file_path)

        shading = [
            ["red", "gray", "#aabbcc"],
            ["112233", "not-a-color", '" onclick="evil'],
        ]
        result = await format_tools.format_table(
            str(file_path), 0, has_header_row=False, shading=shading
        )
        assert result["status"] == "success"

        updated = Document(file_path)
        table = updated.tables[0]

        def _cell_fill(r: int, c: int) -> str | None:
            tc_pr = table.rows[r].cells[c]._tc.tcPr
            if tc_pr is None:
                return None
            shd = tc_pr.find(qn("w:shd"))
            return shd.get(qn("w:fill")) if shd is not None else None

        assert _cell_fill(0, 0) == "FF0000"
        assert _cell_fill(0, 1) == "808080"
        assert _cell_fill(0, 2) == "AABBCC"
        assert _cell_fill(1, 0) == "112233"
        assert _cell_fill(1, 1) is None
        assert _cell_fill(1, 2) is None

    def test_apply_table_style_replaces_existing_shading_with_named_color(self) -> None:
        doc = Document()
        table = doc.add_table(rows=1, cols=1)
        assert apply_table_style(table, shading=[["red"]]) is True
        assert apply_table_style(table, shading=[["blue"]]) is True

        tc_pr = table.rows[0].cells[0]._tc.tcPr
        shd_elements = tc_pr.findall(qn("w:shd"))
        assert len(shd_elements) == 1
        assert shd_elements[0].get(qn("w:fill")) == "0000FF"


class TestRunFormattingConsolidation:
    """Verify unified apply_run_formatting helper shared by copy_run_formatting and core_format_text."""

    def test_apply_run_formatting_only_updates_non_none_attributes(self) -> None:
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("Sample")
        apply_run_formatting(
            run,
            bold=True,
            italic=True,
            underline=True,
            font_name="Arial",
            font_size=Pt(14),
            color_rgb=RGBColor(255, 0, 0),
        )
        # Passing None leaves existing values untouched; False overrides explicitly.
        apply_run_formatting(run, bold=False, italic=None)

        assert run.bold is False
        assert run.italic is True
        assert run.underline is True
        assert run.font.name == "Arial"
        assert run.font.size == Pt(14)
        assert run.font.color.rgb == RGBColor(255, 0, 0)

    def test_copy_run_formatting_copies_all_six_attributes(self) -> None:
        doc = Document()
        para = doc.add_paragraph()
        src = para.add_run("Source")
        src.bold = True
        src.italic = True
        src.underline = True
        src.font.name = "Georgia"
        src.font.size = Pt(13)
        src.font.color.rgb = RGBColor(0, 128, 0)

        dst = para.add_run("Target")
        copy_run_formatting(src, dst)

        assert dst.bold is True
        assert dst.italic is True
        assert dst.underline is True
        assert dst.font.name == "Georgia"
        assert dst.font.size == Pt(13)
        assert dst.font.color.rgb == RGBColor(0, 128, 0)


class TestAtomicCopyAndExtensionNormalization:
    """Verify create_document_copy uses atomic_write_target and shared extension normalization."""

    def test_create_document_copy_normalizes_extension_and_preserves_permissions(
        self, tmp_path: Path
    ) -> None:
        src_path = tmp_path / "report.docx"
        doc = Document()
        doc.add_paragraph("Original content")
        doc.save(src_path)
        os.chmod(src_path, 0o640)

        # Pass source without .docx suffix and omit dest_path
        ok, msg, created_path = create_document_copy(str(tmp_path / "report"))
        assert ok is True
        assert created_path == str(tmp_path / "report_copy.docx")
        assert "report_copy.docx" in msg
        assert Path(created_path).exists()
        assert stat.S_IMODE(os.stat(created_path).st_mode) == 0o640

        # Overwriting an existing destination preserves the destination's permissions via copymode
        dest_path = tmp_path / "existing_target.docx"
        doc.save(dest_path)
        os.chmod(dest_path, 0o600)

        ok2, _, created_path2 = create_document_copy(
            str(src_path), str(tmp_path / "existing_target")
        )
        assert ok2 is True
        assert created_path2 == str(dest_path)
        assert stat.S_IMODE(os.stat(dest_path).st_mode) == 0o600

    def test_create_document_copy_cleans_up_temp_file_on_failure(
        self, tmp_path: Path
    ) -> None:
        src_path = tmp_path / "source.docx"
        Document().save(src_path)
        dest_path = tmp_path / "failed_copy.docx"

        with patch(
            "word_mcp.utils.document_utils.shutil.copy2",
            side_effect=OSError("disk full"),
        ):
            ok, msg, result_path = create_document_copy(str(src_path), str(dest_path))

        assert ok is False
        assert "disk full" in msg
        assert result_path is None
        assert not dest_path.exists()
        # No stray hidden temp files left behind
        assert [p.name for p in tmp_path.iterdir()] == ["source.docx"]

    def test_import_order_has_no_circular_import(self) -> None:
        for script in (
            "import word_mcp.utils; import word_mcp.core",
            "import word_mcp.core; import word_mcp.utils",
            "import word_mcp.validation.document_validators; import word_mcp.utils",
        ):
            proc = subprocess.run(
                [sys.executable, "-c", script],
                capture_output=True,
                text=True,
                check=False,
            )
            assert proc.returncode == 0, proc.stderr

    def test_extension_normalization_parity(self) -> None:
        cases = [
            ("doc", ".docx", "doc.docx"),
            ("doc", "docx", "doc.docx"),
            ("doc.docx", ".docx", "doc.docx"),
            ("doc.DOCX", ".docx", "doc.DOCX"),
            ("report", ".pdf", "report.pdf"),
            ("report", None, "report"),
            ("", ".docx", ""),
            ("   ", ".docx", "   "),
            ("bad\x00name", ".docx", "bad\x00name"),
        ]
        for raw, ext, expected in cases:
            assert normalize_extension(raw, ext) == expected
            assert _normalize_extension(raw, ext) == expected
            if ext == ".docx":
                assert ensure_docx_extension(raw) == expected


class TestHeadersFootersConsolidation:
    """Verify shared section part logic for headers and footers."""

    def test_set_header_and_footer_updates_section_and_accepts_legacy_is_primary(
        self,
    ) -> None:
        doc = Document()
        core_set_section_header(doc, "Header One", section_idx=0, is_primary=False)
        core_set_section_footer(doc, "Footer One", section_idx=0, is_primary=False)

        assert doc.sections[0].header.is_linked_to_previous is False
        assert doc.sections[0].header.paragraphs[0].text == "Header One"
        assert doc.sections[0].footer.is_linked_to_previous is False
        assert doc.sections[0].footer.paragraphs[0].text == "Footer One"

    def test_set_header_and_footer_out_of_bounds_raises(self) -> None:
        doc = Document()
        with pytest.raises(IndexError, match="out of bounds"):
            core_set_section_header(doc, "Oops", section_idx=3)
        with pytest.raises(IndexError, match="out of bounds"):
            core_set_section_footer(doc, "Oops", section_idx=-1)


class TestContextualExceptionMixin:
    """Verify all seven domain exceptions inherit __init__ from _ContextualErrorMixin."""

    @pytest.mark.parametrize(
        ("exc_cls", "expected_base"),
        [
            (DocumentProcessingError, Exception),
            (ValidationError, ValueError),
            (FileOperationError, IOError),
            (SecurityError, PermissionError),
            (StyleError, Exception),
            (ConfigurationError, Exception),
            (ContextualFileNotFoundError, FileNotFoundError),
        ],
    )
    def test_exception_inherits_init_and_preserves_contract(
        self, exc_cls: type[Exception], expected_base: type[Exception]
    ) -> None:
        assert "__init__" not in exc_cls.__dict__
        assert issubclass(exc_cls, _ContextualErrorMixin)
        assert issubclass(exc_cls, expected_base)

        exc = exc_cls(
            "boom",
            suggestion="try again",
            details={"code": 42},
        )
        assert isinstance(exc, expected_base)
        assert str(exc) == "boom"
        assert exc.suggestion == "try again"
        assert exc.details == {"code": 42}

        default_exc = exc_cls("plain")
        assert str(default_exc) == "plain"
        assert default_exc.suggestion is None
        assert default_exc.details is None
