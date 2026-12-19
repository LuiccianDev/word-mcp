"""Tests for centralized domain validators, deferred directory creation, and clean overwrites."""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any
from unittest.mock import patch

import pytest
from docx import Document
from PIL import Image

from word_mcp.core.document_context import document_context
from word_mcp.core.presets import PRESETS, apply_profile_typography
from word_mcp.exception import ValidationError
from word_mcp.tools import (
    batch_tools,
    content_tools,
    document_tools,
    format_tools,
    protection_tools,
)
from word_mcp.validation.document_validators import PathAccess, validate_path
from word_mcp.validation.domain_validators import (
    validate_font_size,
    validate_image_width,
    validate_line_spacing,
    validate_margins,
    validate_non_empty_str,
    validate_non_empty_str_list,
    validate_space_after,
)


def _assert_validation_error(res: dict[str, Any]) -> None:
    assert res["status"] == "error"
    assert res["error_type"] == "validation"
    assert res["recoverable"] is False
    assert isinstance(res["message"], str) and res["message"]
    assert isinstance(res["suggestion"], str) and res["suggestion"]


def _make_sample_docx(path: Path, text: str = "Original paragraph") -> Path:
    doc = Document()
    doc.add_paragraph(text)
    doc.save(path)
    return path


def _make_sample_image(path: Path) -> Path:
    img = Image.new("RGB", (10, 10), color="blue")
    img.save(path)
    return path


# ---------------------------------------------------------------------------
# Unit tests for domain_validators
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "bad_val",
    [0, -1, -10.5, 0.5, 1639, float("nan"), float("inf"), float("-inf"), True, "12"],
)
def test_validate_font_size_rejects_invalid(bad_val: Any) -> None:
    with pytest.raises(ValidationError):
        validate_font_size(bad_val)


@pytest.mark.parametrize("good_val", [1, 1.0, 11, 12.5, 72, 1638.0])
def test_validate_font_size_accepts_valid(good_val: float) -> None:
    assert validate_font_size(good_val) == float(good_val)


@pytest.mark.parametrize(
    "bad_val", [0, -1.5, 0.05, 133.0, float("nan"), float("inf"), float("-inf"), False]
)
def test_validate_line_spacing_rejects_invalid(bad_val: Any) -> None:
    with pytest.raises(ValidationError):
        validate_line_spacing(bad_val)


@pytest.mark.parametrize("good_val", [0.1, 1.0, 1.15, 1.5, 2.0, 132.0])
def test_validate_line_spacing_accepts_valid(good_val: float) -> None:
    assert validate_line_spacing(good_val) == float(good_val)


@pytest.mark.parametrize(
    "bad_val", [-0.1, -6, 1585.0, float("nan"), float("inf"), float("-inf"), True]
)
def test_validate_space_after_rejects_invalid(bad_val: Any) -> None:
    with pytest.raises(ValidationError):
        validate_space_after(bad_val)


@pytest.mark.parametrize("good_val", [0, 0.0, 4.0, 6.0, 1584.0])
def test_validate_space_after_accepts_valid(good_val: float) -> None:
    assert validate_space_after(good_val) == float(good_val)


@pytest.mark.parametrize(
    "bad_margins",
    [
        "not_a_dict",
        {"top": -3.0},
        {"bottom": 500.0},
        {"left": float("nan")},
        {"right": float("inf")},
        {"top": True},
        {"invalid_side": 2.0},
    ],
)
def test_validate_margins_rejects_invalid(bad_margins: Any) -> None:
    with pytest.raises(ValidationError):
        validate_margins(bad_margins)


def test_validate_margins_accepts_valid() -> None:
    result = validate_margins({"top": 0.0, "bottom": 2.5, "left": 3.0, "right": 25.0})
    assert result == {"top": 0.0, "bottom": 2.5, "left": 3.0, "right": 25.0}


@pytest.mark.parametrize(
    "bad_width", [0, 0.0, -2.0, 23.0, float("nan"), float("inf"), float("-inf"), True]
)
def test_validate_image_width_rejects_invalid(bad_width: Any) -> None:
    with pytest.raises(ValidationError):
        validate_image_width(bad_width)


@pytest.mark.parametrize("good_width", [0.01, 1, 3.5, 6.0, 22.0])
def test_validate_image_width_accepts_valid(good_width: float) -> None:
    assert validate_image_width(good_width) == float(good_width)


def test_all_builtin_presets_pass_domain_validation() -> None:
    for name, preset in PRESETS.items():
        doc = Document()
        apply_profile_typography(doc, preset)
        validate_margins(preset["margins"], param_name=f"presets.{name}.margins")


@pytest.mark.parametrize("bad_str", ["", "   ", "\t\n", None, 123])
def test_validate_non_empty_str_rejects_invalid(bad_str: Any) -> None:
    with pytest.raises(ValidationError):
        validate_non_empty_str(bad_str, "field")


def test_validate_non_empty_str_list_rejects_empty_items() -> None:
    with pytest.raises(ValidationError):
        validate_non_empty_str_list([], "items")
    with pytest.raises(ValidationError):
        validate_non_empty_str_list([""], "items")
    with pytest.raises(ValidationError):
        validate_non_empty_str_list(["Section 1", "   "], "items")
    assert validate_non_empty_str_list([" Section 1 ", "Section 2"], "items") == [
        "Section 1",
        "Section 2",
    ]


# ---------------------------------------------------------------------------
# Tool-level numeric validation without side effects
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
@pytest.mark.parametrize(
    "kwargs",
    [
        {"font_size": 0},
        {"font_size": -10},
        {"font_size": float("nan")},
        {"font_size": float("inf")},
        {"line_spacing": 0},
        {"line_spacing": -1.5},
        {"line_spacing": float("nan")},
        {"space_after": -1},
        {"space_after": float("inf")},
        {"margins": {"top": -3.0}},
        {"margins": {"left": 500.0}},
        {"margins": {"right": float("nan")}},
        {"preset": "nonexistent"},
    ],
)
async def test_build_document_rejects_invalid_params_without_creating_dir(
    tmp_path: Path, kwargs: dict[str, Any]
) -> None:
    nested_dir = tmp_path / "never_created_build"
    target = nested_dir / "report.docx"
    res = await batch_tools.build_document(
        filename=str(target),
        elements=[{"type": "paragraph", "text": "Hello"}],
        **kwargs,
    )
    _assert_validation_error(res)
    assert not target.exists()
    assert not nested_dir.exists()


@pytest.mark.asyncio
@pytest.mark.parametrize(
    "kwargs",
    [
        {"font_size": 0},
        {"line_spacing": -1.0},
        {"space_after": -2.0},
        {"margins": {"bottom": -1.0}},
        {"margins": {"top": 500.0}},
        {"font_size": float("nan")},
        {"preset": "unknown_preset"},
    ],
)
async def test_create_from_markdown_rejects_invalid_params_without_creating_dir(
    tmp_path: Path, kwargs: dict[str, Any]
) -> None:
    nested_dir = tmp_path / "never_created_md"
    target = nested_dir / "doc.docx"
    res = await batch_tools.create_from_markdown(
        markdown_content="# Title\n\nBody text",
        filename=str(target),
        **kwargs,
    )
    _assert_validation_error(res)
    assert not target.exists()
    assert not nested_dir.exists()


@pytest.mark.asyncio
@pytest.mark.parametrize(
    "bad_element",
    [
        {"type": "paragraph", "text": "Bad spacing", "line_spacing": -1.0},
        {"type": "paragraph", "text": "Bad spacing", "line_spacing": float("nan")},
        {"type": "paragraph", "text": "Bad space_after", "space_after": -5.0},
        {"type": "paragraph", "text": "Bad space_after", "space_after": float("inf")},
    ],
)
async def test_batch_add_content_rejects_invalid_paragraph_spacing_without_modifying(
    tmp_path: Path, bad_element: dict[str, Any]
) -> None:
    doc_path = _make_sample_docx(tmp_path / "batch_existing.docx", "Keep me")
    res = await batch_tools.batch_add_content(
        filename=str(doc_path),
        elements=[bad_element],
    )
    _assert_validation_error(res)
    reloaded = Document(doc_path)
    assert [p.text for p in reloaded.paragraphs] == ["Keep me"]


@pytest.mark.asyncio
@pytest.mark.parametrize("bad_width", [0, -2.0, float("nan"), float("inf"), 100.0])
async def test_add_picture_and_batch_image_reject_invalid_width(
    tmp_path: Path, bad_width: float
) -> None:
    doc_path = _make_sample_docx(tmp_path / "pic_doc.docx", "Initial")
    img_path = _make_sample_image(tmp_path / "sample.png")

    pic_res = await content_tools.add_picture(
        str(doc_path), str(img_path), width=bad_width
    )
    _assert_validation_error(pic_res)

    batch_res = await batch_tools.batch_add_content(
        filename=str(doc_path),
        elements=[{"type": "image", "path": str(img_path), "width": bad_width}],
    )
    _assert_validation_error(batch_res)

    reloaded = Document(doc_path)
    assert [p.text for p in reloaded.paragraphs] == ["Initial"]


@pytest.mark.asyncio
@pytest.mark.parametrize("bad_size", [0, -10, float("nan"), float("inf"), 2000])
async def test_format_text_and_create_custom_style_reject_invalid_font_size(
    tmp_path: Path, bad_size: Any
) -> None:
    doc_path = _make_sample_docx(tmp_path / "fmt.docx", "Hello world")

    fmt_res = await format_tools.format_text(str(doc_path), 0, 0, 5, font_size=bad_size)
    _assert_validation_error(fmt_res)

    style_res = await format_tools.create_custom_style(
        str(doc_path), "ValidStyle", font_size=bad_size
    )
    _assert_validation_error(style_res)

    reloaded = Document(doc_path)
    assert reloaded.paragraphs[0].text == "Hello world"
    assert "ValidStyle" not in [s.name for s in reloaded.styles]


# ---------------------------------------------------------------------------
# Tool-level empty/whitespace string validation without side effects
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_empty_and_whitespace_strings_rejected_across_tools(
    tmp_path: Path,
) -> None:
    doc_path = _make_sample_docx(tmp_path / "strings.docx", "Hello world")

    for bad_str in ("", "   "):
        bm_res = await content_tools.add_bookmark(str(doc_path), 0, bad_str)
        _assert_validation_error(bm_res)

        hl_text_res = await content_tools.add_hyperlink(
            str(doc_path), 0, bad_str, url="https://example.com"
        )
        _assert_validation_error(hl_text_res)

        hl_bm_res = await content_tools.add_hyperlink(
            str(doc_path), 0, "Click here", bookmark=bad_str
        )
        _assert_validation_error(hl_bm_res)

        sig_res = await protection_tools.add_digital_signature(str(doc_path), bad_str)
        _assert_validation_error(sig_res)

        restr_res = await protection_tools.add_restricted_editing(
            str(doc_path), "secret", [bad_str]
        )
        _assert_validation_error(restr_res)

        style_res = await format_tools.create_custom_style(str(doc_path), bad_str)
        _assert_validation_error(style_res)

    reloaded = Document(doc_path)
    assert [p.text for p in reloaded.paragraphs] == ["Hello world"]
    assert not (tmp_path / "strings.docx.protection").exists()


# ---------------------------------------------------------------------------
# Deferred directory creation & sandbox ancestor checks
# ---------------------------------------------------------------------------


def test_validate_path_create_does_not_create_directories(tmp_path: Path) -> None:
    missing_dir = tmp_path / "deep" / "nested"
    docx_target = missing_dir / "out.docx"
    pdf_target = missing_dir / "out.pdf"

    resolved_docx = validate_path(str(docx_target), PathAccess.DOCX_CREATE)
    assert resolved_docx == docx_target.resolve()
    assert not missing_dir.exists()

    resolved_pdf = validate_path(str(pdf_target), PathAccess.SANDBOX_FILE_WRITE)
    assert resolved_pdf == pdf_target.resolve()
    assert not missing_dir.exists()


@pytest.mark.asyncio
async def test_failed_convert_to_pdf_does_not_create_output_directory(
    tmp_path: Path,
) -> None:
    missing_source = tmp_path / "does_not_exist.docx"
    out_dir = tmp_path / "pdf_never_created"
    out_pdf = out_dir / "result.pdf"

    res = await document_tools.convert_to_pdf(str(missing_source), str(out_pdf))
    assert res["status"] == "error"
    assert res["error_type"] == "file_not_found"
    assert not out_dir.exists()


@pytest.mark.asyncio
async def test_valid_lifecycle_tools_create_parent_directories(tmp_path: Path) -> None:
    # create_document
    created_path = tmp_path / "sub_create" / "a.docx"
    res_create = await document_tools.create_document(str(created_path), title="A")
    assert res_create["status"] == "success"
    assert created_path.is_file()

    # copy_document
    copied_path = tmp_path / "sub_copy" / "b.docx"
    res_copy = await document_tools.copy_document(str(created_path), str(copied_path))
    assert res_copy["status"] == "success"
    assert copied_path.is_file()

    # merge_documents
    merged_path = tmp_path / "sub_merge" / "merged.docx"
    res_merge = await document_tools.merge_documents(
        str(merged_path), [str(created_path), str(copied_path)]
    )
    assert res_merge["status"] == "success"
    assert merged_path.is_file()

    # convert_to_pdf (mocked subprocess/docx2pdf to verify directory creation on start)
    pdf_path = tmp_path / "sub_pdf" / "out.pdf"

    def fake_run(cmd: list[str], **kwargs: Any) -> None:
        outdir = cmd[cmd.index("--outdir") + 1]
        Path(outdir, "a.pdf").write_bytes(b"%PDF-1.4\n")

    with (
        patch("word_mcp.core.document.platform.system", return_value="Linux"),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
    ):
        res_pdf = await document_tools.convert_to_pdf(str(created_path), str(pdf_path))
    assert res_pdf["status"] == "success"
    assert pdf_path.is_file()


# ---------------------------------------------------------------------------
# Clean overwrite behavior via document_context(mode="create")
# ---------------------------------------------------------------------------


def test_document_context_create_mode_overwrites_existing(tmp_path: Path) -> None:
    target = _make_sample_docx(tmp_path / "existing.docx", "Stale paragraph")

    with document_context(target, mode="create") as doc:
        assert len(doc.paragraphs) == 0
        doc.add_paragraph("Fresh paragraph")

    reloaded = Document(target)
    assert [p.text for p in reloaded.paragraphs] == ["Fresh paragraph"]


@pytest.mark.asyncio
async def test_build_document_and_create_from_markdown_overwrite_cleanly(
    tmp_path: Path,
) -> None:
    target = _make_sample_docx(tmp_path / "overwrite.docx", "Old content 1")

    res_build = await batch_tools.build_document(
        filename=str(target),
        elements=[{"type": "paragraph", "text": "New built content"}],
    )
    assert res_build["status"] == "success"
    reloaded_after_build = Document(target)
    assert [p.text for p in reloaded_after_build.paragraphs] == ["New built content"]

    res_md = await batch_tools.create_from_markdown(
        markdown_content="# Fresh Heading\n\nFresh markdown body",
        filename=str(target),
    )
    assert res_md["status"] == "success"
    reloaded_after_md = Document(target)
    texts = [p.text for p in reloaded_after_md.paragraphs]
    assert texts == ["Fresh Heading", "Fresh markdown body"]
    assert "Old content 1" not in texts
    assert "New built content" not in texts
    assert math.isfinite(1.0)
