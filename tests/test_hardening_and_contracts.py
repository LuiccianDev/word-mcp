"""Behavioral tests for sandbox enforcement, OperationError unification, atomic I/O, and compound dispatch."""

from __future__ import annotations

from pathlib import Path
from typing import Any
from unittest.mock import patch

import docx as real_docx
import pytest
from docx import Document
from PIL import Image

from word_mcp.core.document_context import atomic_write_target, document_context
from word_mcp.server import create_server
from word_mcp.tools import (
    batch_tools,
    content_tools,
    document_tools,
    property_tools,
    protection_tools,
)


def _assert_canonical_error(
    payload: dict[str, Any],
    *,
    error_type: str,
    recoverable: bool,
) -> None:
    assert payload["status"] == "error"
    assert payload["error_type"] == error_type
    assert payload["recoverable"] is recoverable
    assert isinstance(payload["message"], str) and payload["message"]
    assert isinstance(payload["suggestion"], str) and payload["suggestion"]


async def _call_tool(server: Any, name: str, arguments: dict[str, Any]) -> Any:
    result = await server.call_tool(name, arguments)
    if hasattr(result, "structured_content") and result.structured_content is not None:
        return result.structured_content
    return result


@pytest.mark.asyncio
async def test_sandbox_enforced_across_primary_and_secondary_paths(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed_dir = tmp_path / "allowed"
    outside_dir = tmp_path / "outside"
    allowed_dir.mkdir()
    outside_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    inside_doc = allowed_dir / "inside.docx"
    Document().save(inside_doc)

    outside_doc = outside_dir / "secret.docx"
    Document().save(outside_doc)

    outside_img = outside_dir / "escape.png"
    Image.new("RGB", (10, 10), color="blue").save(outside_img)

    read_res = await document_tools.get_document_text(str(outside_doc))
    _assert_canonical_error(
        read_res, error_type="security_violation", recoverable=False
    )
    assert "WORD_MCP_DIRS" in read_res["suggestion"]

    traversal_res = await document_tools.get_document_text(
        str(allowed_dir / ".." / "outside" / "secret.docx")
    )
    _assert_canonical_error(
        traversal_res, error_type="security_violation", recoverable=False
    )

    copy_res = await document_tools.copy_document(
        str(inside_doc), str(outside_dir / "copy.docx")
    )
    _assert_canonical_error(
        copy_res, error_type="security_violation", recoverable=False
    )

    merge_res = await document_tools.merge_documents(
        str(allowed_dir / "merged.docx"),
        [str(inside_doc), str(outside_doc)],
    )
    _assert_canonical_error(
        merge_res, error_type="security_violation", recoverable=False
    )

    pdf_res = await document_tools.convert_to_pdf(
        str(inside_doc), str(outside_dir / "out.pdf")
    )
    _assert_canonical_error(pdf_res, error_type="security_violation", recoverable=False)

    pic_res = await content_tools.add_picture(str(inside_doc), str(outside_img))
    _assert_canonical_error(pic_res, error_type="security_violation", recoverable=False)

    list_res = await document_tools.list_available_documents(directory=str(outside_dir))
    _assert_canonical_error(
        list_res, error_type="security_violation", recoverable=False
    )

    batch_img_res = await batch_tools.build_document(
        filename=str(allowed_dir / "batch.docx"),
        elements=[{"type": "image", "path": str(outside_img)}],
    )
    _assert_canonical_error(
        batch_img_res, error_type="security_violation", recoverable=False
    )


@pytest.mark.asyncio
async def test_sandbox_rejects_empty_whitespace_and_nul_paths(
    tmp_path: Path,
) -> None:
    for bad_path in ("", "   ", f"{tmp_path / 'bad'}\x00.docx"):
        res = await document_tools.get_document_text(bad_path)
        _assert_canonical_error(res, error_type="validation", recoverable=True)


@pytest.mark.asyncio
async def test_list_available_documents_scopes_to_requested_directory(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dir_a = tmp_path / "a"
    dir_b = tmp_path / "b"
    dir_a.mkdir()
    dir_b.mkdir()
    Document().save(dir_a / "alpha.docx")
    Document().save(dir_b / "beta.docx")
    monkeypatch.setenv("WORD_MCP_DIRS", f"{dir_a},{dir_b}")

    scoped = await document_tools.list_available_documents(directory=str(dir_b))
    assert scoped["status"] == "success"
    assert [doc["name"] for doc in scoped["documents"]] == ["beta.docx"]


@pytest.mark.asyncio
async def test_unified_operation_error_shape_across_tools(tmp_path: Path) -> None:
    doc_path = tmp_path / "sample.docx"
    doc = Document()
    doc.add_paragraph("Hello world.")
    doc.save(doc_path)

    empty_props = await property_tools.set_core_properties(str(doc_path))
    _assert_canonical_error(empty_props, error_type="validation", recoverable=True)

    empty_sections = await protection_tools.add_restricted_editing(
        str(doc_path), "pw", []
    )
    _assert_canonical_error(empty_sections, error_type="validation", recoverable=True)

    not_found_replace = await content_tools.search_and_replace(
        str(doc_path), "absent_token", "replacement"
    )
    _assert_canonical_error(
        not_found_replace, error_type="validation", recoverable=True
    )

    missing_batch = await batch_tools.batch_add_content(
        elements=[{"type": "paragraph", "text": "x"}],
        filename=str(tmp_path / "missing.docx"),
    )
    _assert_canonical_error(
        missing_batch, error_type="file_not_found", recoverable=False
    )

    conflict_batch = await batch_tools.build_document(
        filename=str(tmp_path / "a.docx"),
        file_path=str(tmp_path / "b.docx"),
    )
    _assert_canonical_error(conflict_batch, error_type="validation", recoverable=True)

    rel_alias = await batch_tools.build_document(
        file_path=str(tmp_path / "subdir" / "alias_no_ext"),
        elements=[{"type": "paragraph", "text": "Normalized"}],
    )
    assert rel_alias["status"] == "success"
    assert rel_alias["filename"].endswith("alias_no_ext.docx")
    assert Path(rel_alias["filename"]).is_file()


@pytest.mark.asyncio
async def test_read_tools_open_document_only_once(tmp_path: Path) -> None:
    doc_path = tmp_path / "single_open.docx"
    doc = Document()
    doc.add_heading("Section One", level=1)
    doc.add_paragraph("Body line.")
    doc.save(doc_path)

    open_count = 0
    real_factory = real_docx.Document

    def counting_document(*args: Any, **kwargs: Any) -> Any:
        nonlocal open_count
        open_count += 1
        return real_factory(*args, **kwargs)

    with patch(
        "word_mcp.core.document_context.Document", side_effect=counting_document
    ):
        text_res = await document_tools.get_document_text(str(doc_path))
        assert text_res["status"] == "success"
        assert open_count == 1

        open_count = 0
        outline_res = await document_tools.get_document_outline(str(doc_path))
        assert len(outline_res["paragraphs"]) == 2
        assert open_count == 1

        open_count = 0
        range_res = await document_tools.read_document_range(str(doc_path))
        assert range_res["status"] == "success"
        assert open_count == 1


def test_atomic_write_and_document_context_rollback_on_exception(
    tmp_path: Path,
) -> None:
    doc_path = tmp_path / "atomic.docx"
    doc = Document()
    doc.add_paragraph("Original content")
    doc.save(doc_path)

    with pytest.raises(RuntimeError, match="abort"):
        with document_context(str(doc_path), mode="write") as opened:
            opened.add_paragraph("Unsaved change")
            raise RuntimeError("abort")

    reloaded = Document(doc_path)
    assert [p.text for p in reloaded.paragraphs] == ["Original content"]
    leftovers = [p for p in tmp_path.iterdir() if p.name != "atomic.docx"]
    assert leftovers == []

    with pytest.raises(ValueError, match="mid-write"):
        with atomic_write_target(doc_path) as tmp_target:
            tmp_target.write_bytes(b"partial-corrupt")
            raise ValueError("mid-write")

    reloaded_after = Document(doc_path)
    assert [p.text for p in reloaded_after.paragraphs] == ["Original content"]
    leftovers_after = [p for p in tmp_path.iterdir() if p.name != "atomic.docx"]
    assert leftovers_after == []


@pytest.mark.asyncio
async def test_verify_document_on_unprotected_and_encrypted_docx(
    tmp_path: Path,
) -> None:
    doc_path = tmp_path / "protected.docx"
    doc = Document()
    doc.add_paragraph("Confidential body")
    doc.save(doc_path)

    plain_verify = await protection_tools.verify_document(str(doc_path))
    assert plain_verify["status"] == "success"
    assert plain_verify["success"] is False

    enc_res = await protection_tools.protect_document(str(doc_path), "s3cr3t")
    assert enc_res["status"] == "success"
    assert enc_res["success"] is True

    enc_verify_no_pw = await protection_tools.verify_document(str(doc_path))
    assert enc_verify_no_pw["status"] == "success"
    assert enc_verify_no_pw["success"] is True

    enc_verify_bad_pw = await protection_tools.verify_document(
        str(doc_path), password="wrong"
    )
    assert enc_verify_bad_pw["status"] == "success"
    assert enc_verify_bad_pw["success"] is False

    enc_verify_ok = await protection_tools.verify_document(
        str(doc_path), password="s3cr3t"
    )
    assert enc_verify_ok["status"] == "success"
    assert enc_verify_ok["success"] is True

    bad_unprotect = await protection_tools.unprotect_document(str(doc_path), "wrong")
    _assert_canonical_error(bad_unprotect, error_type="validation", recoverable=True)

    ok_unprotect = await protection_tools.unprotect_document(str(doc_path), "s3cr3t")
    assert ok_unprotect["status"] == "success"
    assert ok_unprotect["success"] is True


@pytest.mark.asyncio
async def test_compound_rich_help_required_signatures_aliases_and_bool_guard(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    server = create_server()

    doc_help = await _call_tool(server, "word_document", {"action": "help"})
    assert doc_help["aliases"] == {"file_path": "filename"}
    assert "required" in doc_help["actions"]["create"]
    assert "optional" in doc_help["actions"]["create"]

    expected_required_filename = [
        ("word_content", "add_hyperlink"),
        ("word_content", "add_bookmark"),
        ("word_format", "add_header"),
        ("word_format", "add_footer"),
        ("word_property", "get_properties"),
        ("word_property", "set_properties"),
        ("word_property", "set_page_layout"),
    ]
    for group, action in expected_required_filename:
        group_help = await _call_tool(server, group, {"action": "help"})
        assert "filename" in group_help["actions"][action]["required"]

    doc_path = tmp_path / "compound_alias.docx"
    Document().save(doc_path)

    header_res = await _call_tool(
        server,
        "word_format",
        {
            "action": "add_header",
            "params": {"file_path": str(doc_path), "text": "Alias Header"},
        },
    )
    assert header_res["status"] == "success"

    conflict_result = await server.call_tool(
        "word_format",
        {
            "action": "add_header",
            "params": {
                "filename": str(doc_path),
                "file_path": str(doc_path),
                "text": "Conflict",
            },
        },
    )
    assert conflict_result.is_error is True
    assert isinstance(conflict_result.structured_content, dict)
    _assert_canonical_error(
        conflict_result.structured_content,
        error_type="validation",
        recoverable=False,
    )
    assert "not both" in conflict_result.structured_content["message"]

    bool_level_result = await server.call_tool(
        "word_content",
        {
            "action": "add_heading",
            "params": {"filename": str(doc_path), "text": "Title", "level": True},
        },
    )
    assert bool_level_result.is_error is True
    assert isinstance(bool_level_result.structured_content, dict)
    _assert_canonical_error(
        bool_level_result.structured_content,
        error_type="validation",
        recoverable=False,
    )
    assert "Invalid type for 'level'" in bool_level_result.structured_content["message"]

    bool_width_result = await server.call_tool(
        "word_content",
        {
            "action": "add_picture",
            "params": {
                "filename": str(doc_path),
                "image_path": str(tmp_path / "x.png"),
                "width": True,
            },
        },
    )
    assert bool_width_result.is_error is True
    assert isinstance(bool_width_result.structured_content, dict)
    _assert_canonical_error(
        bool_width_result.structured_content,
        error_type="validation",
        recoverable=False,
    )
    assert "Invalid type for 'width'" in bool_width_result.structured_content["message"]


@pytest.mark.asyncio
async def test_thermos_edge_cases_batch_image_positional_dir_and_corrupt_verify(
    tmp_path: Path,
) -> None:
    from word_mcp.tools.compound_tools import (
        _GROUP_SPECS,
        _build_group_description,
        _get_action_spec,
    )

    for spec in _GROUP_SPECS:
        desc = _build_group_description(spec)
        assert "action='help'" in desc
        for action_name, handler in spec.actions.items():
            action_spec = _get_action_spec(action_name, handler)
            assert action_spec.to_help_dict()["description"]

    doc_path = tmp_path / "valid.docx"
    Document().save(doc_path)

    bad_img_nul = await batch_tools.build_document(
        filename=str(tmp_path / "out.docx"),
        elements=[{"type": "image", "path": f"{tmp_path / 'bad'}\x00.png"}],
    )
    _assert_canonical_error(bad_img_nul, error_type="validation", recoverable=True)

    missing_img = await batch_tools.build_document(
        filename=str(tmp_path / "out2.docx"),
        elements=[{"type": "image", "path": str(tmp_path / "missing.png")}],
    )
    _assert_canonical_error(missing_img, error_type="file_not_found", recoverable=False)

    pos_conflict = await batch_tools.build_document(
        str(tmp_path / "a.docx"),
        file_path=str(tmp_path / "b.docx"),
    )
    _assert_canonical_error(pos_conflict, error_type="validation", recoverable=True)

    dir_as_docx = tmp_path / "folder.docx"
    dir_as_docx.mkdir()
    dir_read = await document_tools.get_document_text(str(dir_as_docx))
    _assert_canonical_error(dir_read, error_type="validation", recoverable=True)

    empty_docx = tmp_path / "empty.docx"
    empty_docx.write_bytes(b"")
    verify_empty = await protection_tools.verify_document(str(empty_docx))
    _assert_canonical_error(
        verify_empty, error_type="document_processing", recoverable=True
    )


@pytest.mark.asyncio
async def test_security_unc_device_and_reserved_names_rejected_before_resolve(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    for bad_path in (
        r"\\attacker.example\share\evil.docx",
        "//attacker.example/share/evil.docx",
        r"\\.\pipe\word_mcp_probe",
        r"\\?\C:\temp\evil.docx",
    ):
        res = await document_tools.get_document_text(bad_path)
        _assert_canonical_error(res, error_type="security_violation", recoverable=False)

    for reserved_name in ("CON.docx", "NUL.docx", "COM1.docx"):
        res = await document_tools.create_document(str(tmp_path / reserved_name))
        _assert_canonical_error(res, error_type="validation", recoverable=True)


@pytest.mark.asyncio
async def test_ooxml_zip_bomb_rejected_before_document_open(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import zipfile

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    bomb_path = tmp_path / "bomb.docx"
    with zipfile.ZipFile(bomb_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("word/document.xml", "A" * (2 * 1024 * 1024))

    res = await document_tools.get_document_text(str(bomb_path))
    _assert_canonical_error(res, error_type="document_processing", recoverable=True)


@pytest.mark.asyncio
async def test_single_open_ooxml_validation_and_preflight_preservation(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import builtins
    import zipfile

    import word_mcp.core.document_context as dc_mod
    import word_mcp.validation.document_validators as dv_mod

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    valid_path = tmp_path / "single_stream.docx"
    doc = Document()
    doc.add_paragraph("Hello single open")
    doc.save(valid_path)

    real_open = builtins.open
    real_check = dv_mod._fast_check_ooxml_zip
    open_calls: list[Path] = []
    check_sources: list[Any] = []

    def tracking_open(file: Any, mode: str = "r", *args: Any, **kwargs: Any) -> Any:
        try:
            if Path(file).resolve() == valid_path.resolve() and "r" in mode:
                open_calls.append(Path(file))
        except TypeError:
            pass
        return real_open(file, mode, *args, **kwargs)

    def tracking_check(source: Any, **kwargs: Any) -> None:
        check_sources.append(source)
        return real_check(source, **kwargs)

    with (
        patch.object(builtins, "open", side_effect=tracking_open),
        patch.object(dv_mod, "_fast_check_ooxml_zip", side_effect=tracking_check),
        patch.object(dc_mod, "_fast_check_ooxml_zip", side_effect=tracking_check),
    ):
        read_res = await document_tools.get_document_text(str(valid_path))
        assert read_res["status"] == "success"
        assert len(open_calls) == 1
        assert len(check_sources) == 1
        assert not isinstance(check_sources[0], Path)

        open_calls.clear()
        check_sources.clear()
        write_res = await content_tools.add_paragraph(str(valid_path), "Second line")
        assert write_res["status"] == "success"
        assert len(open_calls) == 1
        assert len(check_sources) == 1
        assert not isinstance(check_sources[0], Path)

    # Corrupt file and ZIP bomb are still rejected before Document(...) is invoked
    corrupt_path = tmp_path / "corrupt.docx"
    corrupt_path.write_bytes(b"not a zip archive")

    bomb_path = tmp_path / "bomb_single.docx"
    with zipfile.ZipFile(bomb_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("word/document.xml", "A" * (2 * 1024 * 1024))

    with patch.object(dc_mod, "Document") as mock_document:
        corrupt_read = await document_tools.get_document_text(str(corrupt_path))
        _assert_canonical_error(
            corrupt_read, error_type="document_processing", recoverable=True
        )
        corrupt_write = await content_tools.add_paragraph(str(corrupt_path), "Nope")
        _assert_canonical_error(
            corrupt_write, error_type="document_processing", recoverable=True
        )
        bomb_write = await content_tools.add_paragraph(str(bomb_path), "Nope")
        _assert_canonical_error(
            bomb_write, error_type="document_processing", recoverable=True
        )
        mock_document.assert_not_called()

    # Tools without document_context keep preflight OOXML validation active
    copy_corrupt = await document_tools.copy_document(
        str(corrupt_path), str(tmp_path / "copy_out.docx")
    )
    _assert_canonical_error(
        copy_corrupt, error_type="document_processing", recoverable=True
    )

    protect_corrupt = await protection_tools.protect_document(
        str(corrupt_path), "secret"
    )
    _assert_canonical_error(
        protect_corrupt, error_type="document_processing", recoverable=True
    )

    restricted_corrupt = await protection_tools.add_restricted_editing(
        str(corrupt_path), "secret", []
    )
    _assert_canonical_error(
        restricted_corrupt, error_type="document_processing", recoverable=True
    )


@pytest.mark.asyncio
async def test_protection_empty_password_signature_tamper_and_sidecar_hardening(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from word_mcp.core.protection import remove_protection_info, verify_password

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    enc_doc = tmp_path / "enc.docx"
    Document().save(enc_doc)
    await protection_tools.protect_document(str(enc_doc), "TopSecret1!")

    empty_enc = await protection_tools.verify_document(str(enc_doc), password="")
    assert empty_enc["status"] == "success"
    assert empty_enc["success"] is False

    restricted_doc = tmp_path / "restricted.docx"
    Document().save(restricted_doc)
    await protection_tools.add_restricted_editing(
        str(restricted_doc), "Restr1!", ["Section 1"]
    )
    empty_restr = await protection_tools.verify_document(
        str(restricted_doc), password=""
    )
    assert empty_restr["status"] == "success"
    assert empty_restr["success"] is False

    ok_remove, msg_remove = remove_protection_info(str(restricted_doc), password="")
    assert ok_remove is False
    assert msg_remove == "Incorrect password"
    ok_none, _ = remove_protection_info(str(restricted_doc), password=None)
    assert ok_none is False

    assert verify_password("pw", "pbkdf2_sha256$999999999$salt$abcd") is False
    assert verify_password("pw", "pbkdf2_sha256$1$salt$abcd") is False

    signed_doc = tmp_path / "signed.docx"
    d = Document()
    d.add_paragraph("Contract Clause 1")
    tbl = d.add_table(rows=1, cols=2)
    tbl.cell(0, 0).text = "Amount"
    tbl.cell(0, 1).text = "$100"
    d.save(signed_doc)

    sign_res = await protection_tools.add_digital_signature(
        str(signed_doc), "Alice", reason="Approval"
    )
    assert sign_res["status"] == "success"

    verify_ok = await protection_tools.verify_document(str(signed_doc))
    assert verify_ok["status"] == "success"
    assert verify_ok["success"] is True

    tampered = Document(signed_doc)
    tampered.tables[0].cell(0, 1).text = "$999"
    tampered.save(signed_doc)

    verify_tampered = await protection_tools.verify_document(str(signed_doc))
    assert verify_tampered["status"] == "success"
    assert verify_tampered["success"] is False


@pytest.mark.asyncio
async def test_protection_sidecar_symlink_rejected(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "linked.docx"
    Document().save(doc_path)
    outside_secret = tmp_path.parent / "outside_secret.json"
    outside_secret.write_text('{"type": "password"}', encoding="utf-8")
    meta_link = tmp_path / "linked.protection"

    try:
        os.symlink(outside_secret, meta_link)
    except (OSError, NotImplementedError):
        pytest.skip("Symlink creation requires elevated privileges on this host")

    res = await protection_tools.verify_document(str(doc_path))
    _assert_canonical_error(res, error_type="security_violation", recoverable=False)


@pytest.mark.asyncio
async def test_hyperlink_scheme_allowlist_and_unique_bookmark_ids(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from docx.oxml.ns import qn

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "links.docx"
    doc = Document()
    doc.add_paragraph("Visit link")
    doc.save(doc_path)

    for unsafe in (
        "javascript:alert(1)",
        "file:///etc/passwd",
        r"\\attacker\share\doc",
        "smb://attacker/share",
    ):
        bad = await content_tools.add_hyperlink(str(doc_path), 0, "Bad", url=unsafe)
        _assert_canonical_error(bad, error_type="validation", recoverable=True)

    ok_https = await content_tools.add_hyperlink(
        str(doc_path), 0, "Safe", url="https://example.com"
    )
    assert ok_https["status"] == "success"
    ok_mailto = await content_tools.add_hyperlink(
        str(doc_path), 0, "Mail", url="mailto:security@example.com"
    )
    assert ok_mailto["status"] == "success"

    await content_tools.add_bookmark(str(doc_path), 0, "BM1")
    await content_tools.add_bookmark(str(doc_path), 0, "BM2")
    reloaded = Document(doc_path)
    ids = [el.get(qn("w:id")) for el in reloaded.element.xpath(".//w:bookmarkStart")]
    assert ids == ["0", "1"]


@pytest.mark.asyncio
async def test_resource_caps_and_list_available_documents_hygiene(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from word_mcp.tools import footnote_tools

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "bounds.docx"
    Document().save(doc_path)

    bad_table = await content_tools.add_table(str(doc_path), rows=50_000, cols=10)
    _assert_canonical_error(bad_table, error_type="validation", recoverable=True)

    bad_fn = await footnote_tools.customize_footnote_style(
        str(doc_path), start_number=100_000
    )
    _assert_canonical_error(bad_fn, error_type="validation", recoverable=True)

    (tmp_path / "folder.docx").mkdir()
    listed = await document_tools.list_available_documents(directory=str(tmp_path))
    assert listed["status"] == "success"
    assert [d["name"] for d in listed["documents"]] == ["bounds.docx"]


@pytest.mark.asyncio
async def test_core_format_search_replace_and_merge_preserve_structure(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    fmt_path = tmp_path / "fmt.docx"
    d = Document()
    p = d.add_paragraph()
    r1 = p.add_run("Hello ")
    r1.bold = True
    p.add_run("world today")
    d.save(fmt_path)

    await content_tools.batch_edit_document(
        str(fmt_path),
        operations=[{"op": "replace_text", "old_text": "Hello", "new_text": "Hi"}],
    )
    from word_mcp.tools import format_tools

    await format_tools.format_text(str(fmt_path), 0, 3, 8, italic=True)
    reloaded_fmt = Document(fmt_path)
    assert reloaded_fmt.paragraphs[0].text == "Hi world today"
    assert reloaded_fmt.paragraphs[0].runs[0].bold is True
    assert reloaded_fmt.paragraphs[0].runs[1].italic is True

    split_path = tmp_path / "split.docx"
    sd = Document()
    sp = sd.add_paragraph()
    sp.add_run("{{CLIENT_")
    sp.add_run("NAME}} and {{CLIENT_")
    sp.add_run("NAME}}")
    sd.sections[0].header.paragraphs[0].text = "Header {{CLIENT_NAME}}"
    sd.add_section()
    sd.save(split_path)

    rep_res = await content_tools.search_and_replace(
        str(split_path), "{{CLIENT_NAME}}", "Acme"
    )
    assert rep_res["status"] == "success"
    assert rep_res["details"]["replacements_made"] == 3
    reloaded_split = Document(split_path)
    assert reloaded_split.paragraphs[0].text == "Acme and Acme"
    assert reloaded_split.sections[0].header.paragraphs[0].text == "Header Acme"

    rep_expand = await content_tools.search_and_replace(
        str(split_path), "Acme", "Acme Corp"
    )
    assert rep_expand["status"] == "success"
    assert rep_expand["details"]["replacements_made"] == 3
    assert (
        Document(split_path).sections[0].header.paragraphs[0].text == "Header Acme Corp"
    )

    src1 = tmp_path / "src1.docx"
    s1 = Document()
    mp = s1.add_paragraph()
    mr1 = mp.add_run("Bold ")
    mr1.bold = True
    mr2 = mp.add_run("Italic")
    mr2.italic = True
    t = s1.add_table(rows=1, cols=1)
    t.cell(0, 0).text = "Middle Table"
    s1.add_paragraph("After Table")
    s1.save(src1)

    merged_path = tmp_path / "merged.docx"
    merge_res = await document_tools.merge_documents(
        str(merged_path), [str(src1)], add_page_breaks=False
    )
    assert merge_res["status"] == "success"
    merged = Document(merged_path)
    body_tags = [child.tag.rsplit("}", 1)[-1] for child in merged.element.body]
    p_indices = [i for i, tag in enumerate(body_tags) if tag == "p"]
    tbl_indices = [i for i, tag in enumerate(body_tags) if tag == "tbl"]
    assert len(tbl_indices) == 1
    assert p_indices[0] < tbl_indices[0] < p_indices[-1]
    assert merged.paragraphs[0].runs[0].bold is True
    assert merged.paragraphs[0].runs[1].italic is True


def test_cli_rejects_removed_sse_flags() -> None:
    from word_mcp.__main__ import parse_args

    parsed = parse_args([])
    assert not hasattr(parsed, "transport")
    assert not hasattr(parsed, "host")
    assert not hasattr(parsed, "port")
    assert not hasattr(parsed, "allow_remote")

    for argv in (
        ["--transport", "sse"],
        ["--host", "127.0.0.1"],
        ["--port", "8000"],
        ["--allow-remote"],
    ):
        with pytest.raises(SystemExit):
            parse_args(argv)


def test_cli_main_runs_stdio_transport(monkeypatch: pytest.MonkeyPatch) -> None:
    import sys

    import word_mcp.server as server_mod
    from word_mcp.__main__ import main

    calls: list[dict[str, object]] = []

    class _StubServer:
        def run(self, **kwargs: object) -> None:
            calls.append(kwargs)

    monkeypatch.setattr(sys, "argv", ["luiccian-word-mcp"])
    monkeypatch.setattr(server_mod, "create_server", lambda: _StubServer())

    main()
    assert calls == [{"transport": "stdio", "show_banner": False}]


def test_token_efficiency_bounds_for_search_read_and_tables(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from word_mcp.core.document import (
        MAX_FIND_TEXT_MATCHES,
        MAX_READ_RANGE_CHARS,
        core_find_text,
        core_read_range,
    )
    from word_mcp.core.tables import (
        MAX_BULK_TABLE_ROWS_TOTAL,
        MAX_TABLE_CELL_CHARS,
        core_get_tables,
    )
    from word_mcp.server import create_server

    monkeypatch.setenv("WORD_MCP_TOOLS", "full")
    full_instructions = create_server().instructions or ""
    assert "get_document_outline" in full_instructions
    assert "read_range" not in full_instructions
    assert "get_tables" not in full_instructions
    assert "batch_edit" not in full_instructions

    doc = Document()
    # Match far past index 100 verifies match-centered context
    doc.add_paragraph("A" * 200 + "NEEDLE_TOKEN" + "B" * 200)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.cell(0, 0).text = "C" * 150 + "TABLE_TOKEN" + "D" * 150
    for _ in range(MAX_FIND_TEXT_MATCHES + 25):
        doc.add_paragraph("repeat_hit")

    found_center = core_find_text(doc, "NEEDLE_TOKEN")
    assert found_center["total_count"] == 1
    assert found_center["truncated"] is False
    assert "NEEDLE_TOKEN" in found_center["occurrences"][0]["context"]
    assert found_center["occurrences"][0]["context"].startswith("...")

    found_table = core_find_text(doc, "TABLE_TOKEN")
    assert found_table["total_count"] == 1
    assert found_table["occurrences"][0]["location"] == "Table 0, Row 0, Cell 0"
    assert "TABLE_TOKEN" in found_table["occurrences"][0]["context"]

    found_capped = core_find_text(doc, "repeat_hit")
    assert found_capped["total_count"] == MAX_FIND_TEXT_MATCHES + 25
    assert len(found_capped["occurrences"]) == MAX_FIND_TEXT_MATCHES
    assert found_capped["truncated"] is True

    # Empty/whitespace section_heading returns section_found=False
    empty_sec = core_read_range(doc, section_heading="   ")
    assert empty_sec["section_found"] is False
    assert empty_sec["returned_count"] == 0

    # Single oversized first paragraph is truncated to max_chars and capped at MAX_READ_RANGE_CHARS
    big_doc = Document()
    big_doc.add_paragraph("X" * (MAX_READ_RANGE_CHARS + 100))
    big_doc.add_paragraph("second")
    ranged = core_read_range(big_doc, start_index=0, max_chars=120)
    assert ranged["truncated"] is True
    assert ranged["returned_count"] == 1
    assert ranged["paragraphs"][0]["text"] == "X" * 120 + "..."
    assert ranged["next_index"] == 1

    ranged_ceiling = core_read_range(big_doc, start_index=0, max_chars=999_999)
    assert ranged_ceiling["truncated"] is True
    assert len(ranged_ceiling["paragraphs"][0]["text"]) == MAX_READ_RANGE_CHARS + 3

    # Oversized table cell and multi-table bulk row budget are bounded
    tbl_doc = Document()
    for _ in range(4):
        table = tbl_doc.add_table(rows=80, cols=1)
        table.cell(0, 0).text = "H" * (MAX_TABLE_CELL_CHARS + 50)
    tables_res = core_get_tables(
        tbl_doc, table_index=None, include_rows=True, row_limit=100
    )
    assert tables_res["tables"][0]["cells_truncated"] is True
    assert len(tables_res["tables"][0]["headers"][0]) == MAX_TABLE_CELL_CHARS + 3
    total_returned_rows = sum(len(t["rows"]) for t in tables_res["tables"])
    assert total_returned_rows == MAX_BULK_TABLE_ROWS_TOTAL
    assert tables_res["tables"][-1]["truncated"] is True


def test_relative_paths_anchor_to_primary_allowed_dir_independent_of_cwd(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os

    from word_mcp.exception.exception_core import SecurityError
    from word_mcp.utils.security import resolve_sandboxed_path
    from word_mcp.validation.document_validators import PathAccess, validate_path

    primary_dir = tmp_path / "primary"
    secondary_dir = tmp_path / "secondary"
    unrelated_cwd = tmp_path / "unrelated_cwd"
    outside_dir = tmp_path / "outside"
    for d in (primary_dir, secondary_dir, unrelated_cwd, outside_dir):
        d.mkdir()

    monkeypatch.setenv("WORD_MCP_DIRS", f"{primary_dir},{secondary_dir}")
    monkeypatch.chdir(unrelated_cwd)

    assert resolve_sandboxed_path("test.docx") == (primary_dir / "test.docx").resolve()
    assert (
        resolve_sandboxed_path("nested/report.docx")
        == (primary_dir / "nested" / "report.docx").resolve()
    )
    assert (
        validate_path("created.docx", PathAccess.DOCX_CREATE)
        == (primary_dir / "created.docx").resolve()
    )

    with pytest.raises(SecurityError):
        resolve_sandboxed_path("../outside/secret.docx")

    # Sandbox-first ordering: escaping relative path raises SecurityError even if missing.
    with pytest.raises(SecurityError):
        validate_path("../outside/nonexistent.docx", PathAccess.DOCX_READ)

    outside_secret = outside_dir / "secret.docx"
    Document().save(outside_secret)
    escape_link = primary_dir / "escape_link.docx"
    try:
        os.symlink(outside_secret, escape_link)
    except (OSError, NotImplementedError):
        pass
    else:
        with pytest.raises(SecurityError):
            resolve_sandboxed_path("escape_link.docx")


def test_tilde_expansion_in_allowed_dirs_and_path_arguments(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from word_mcp.exception.exception_core import SecurityError, ValidationError
    from word_mcp.utils.security import (
        get_allowed_directories,
        resolve_sandboxed_path,
    )
    from word_mcp.validation.document_validators import PathAccess, validate_path

    fake_home = tmp_path / "home"
    docs_dir = fake_home / "Documents"
    other_dir = fake_home / "Other"
    unrelated_cwd = tmp_path / "cwd"
    for d in (docs_dir, other_dir, unrelated_cwd):
        d.mkdir(parents=True)

    monkeypatch.setenv("HOME", str(fake_home))
    monkeypatch.setenv("USERPROFILE", str(fake_home))
    monkeypatch.chdir(unrelated_cwd)

    # WORD_MCP_DIRS with tilde expands to fake_home/Documents (not cwd/~/Documents).
    monkeypatch.setenv("WORD_MCP_DIRS", "~/Documents")
    monkeypatch.delenv("MCP_ALLOWED_DIRECTORIES", raising=False)
    assert get_allowed_directories() == [str(docs_dir.resolve())]
    assert not (unrelated_cwd / "~").exists()

    # Legacy MCP_ALLOWED_DIRECTORIES also expands tilde.
    monkeypatch.delenv("WORD_MCP_DIRS", raising=False)
    monkeypatch.setenv("MCP_ALLOWED_DIRECTORIES", "~/Documents")
    assert get_allowed_directories() == [str(docs_dir.resolve())]

    monkeypatch.setenv("WORD_MCP_DIRS", "~/Documents")
    assert (
        resolve_sandboxed_path("~/Documents/test.docx")
        == (docs_dir / "test.docx").resolve()
    )
    assert (
        validate_path("~/Documents/new.docx", PathAccess.DOCX_CREATE)
        == (docs_dir / "new.docx").resolve()
    )

    with pytest.raises(SecurityError):
        resolve_sandboxed_path("~/Other/secret.docx")

    with pytest.raises(SecurityError):
        validate_path("~/Other/missing.docx", PathAccess.DOCX_READ)

    with pytest.raises(ValidationError):
        resolve_sandboxed_path("~/Documents/CON.docx")


@pytest.mark.asyncio
async def test_tools_and_list_available_documents_support_relative_and_tilde_paths(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake_home = tmp_path / "home"
    docs_dir = fake_home / "Documents"
    sub_dir = docs_dir / "sub"
    outside_dir = fake_home / "Outside"
    unrelated_cwd = tmp_path / "bundle_dir"
    for d in (sub_dir, outside_dir, unrelated_cwd):
        d.mkdir(parents=True)

    monkeypatch.setenv("HOME", str(fake_home))
    monkeypatch.setenv("USERPROFILE", str(fake_home))
    monkeypatch.setenv("WORD_MCP_DIRS", "~/Documents")
    monkeypatch.chdir(unrelated_cwd)

    created = await document_tools.create_document("test.docx", title="Relative Test")
    assert created["status"] == "success"
    assert (docs_dir / "test.docx").is_file()
    assert not (unrelated_cwd / "test.docx").exists()

    read_back = await document_tools.get_document_text("test.docx")
    assert read_back["status"] == "success"

    tilde_created = await document_tools.create_document("~/Documents/sub/tilde.docx")
    assert tilde_created["status"] == "success"
    assert (sub_dir / "tilde.docx").is_file()

    listed_root = await document_tools.list_available_documents(directory=".")
    assert listed_root["status"] == "success"
    assert [d["name"] for d in listed_root["documents"]] == ["test.docx"]

    listed_sub = await document_tools.list_available_documents(directory="sub")
    assert listed_sub["status"] == "success"
    assert [d["name"] for d in listed_sub["documents"]] == ["tilde.docx"]

    listed_tilde = await document_tools.list_available_documents(
        directory="~/Documents/sub"
    )
    assert listed_tilde["status"] == "success"
    assert [d["name"] for d in listed_tilde["documents"]] == ["tilde.docx"]

    listed_escape = await document_tools.list_available_documents(
        directory="../Outside"
    )
    _assert_canonical_error(
        listed_escape, error_type="security_violation", recoverable=False
    )

    instructions = create_server().instructions or ""
    assert "WORD_MCP_DIRS" in instructions
    assert "first directory" in instructions
    assert "`~`" in instructions




@pytest.mark.asyncio
async def test_rejected_create_tools_leave_no_orphan_directories(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed_dir = tmp_path / "allowed"
    outside_dir = tmp_path / "outside"
    allowed_dir.mkdir()
    outside_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    inside_doc = allowed_dir / "source.docx"
    Document().save(inside_doc)
    outside_doc = outside_dir / "secret.docx"
    Document().save(outside_doc)
    outside_img = outside_dir / "escape.png"
    Image.new("RGB", (10, 10), color="red").save(outside_img)

    # 1. merge_documents with nested target and out-of-sandbox source
    merge_nested = allowed_dir / "should_not_exist" / "nested" / "merged.docx"
    merge_res = await document_tools.merge_documents(
        str(merge_nested), [str(inside_doc), str(outside_doc)]
    )
    _assert_canonical_error(
        merge_res, error_type="security_violation", recoverable=False
    )
    assert not (allowed_dir / "should_not_exist").exists()

    # 2. build_document with nested target and invalid elements
    build_invalid_nested = allowed_dir / "bad_elements" / "sub" / "out.docx"
    build_invalid_res = await batch_tools.build_document(
        filename=str(build_invalid_nested),
        elements=[{"type": "nonexistent_element_type", "text": "x"}],
    )
    _assert_canonical_error(
        build_invalid_res, error_type="validation", recoverable=False
    )
    assert not (allowed_dir / "bad_elements").exists()

    # 3. build_document with nested target and out-of-sandbox image
    build_img_nested = allowed_dir / "bad_img" / "sub" / "out.docx"
    build_img_res = await batch_tools.build_document(
        filename=str(build_img_nested),
        elements=[{"type": "image", "path": str(outside_img)}],
    )
    _assert_canonical_error(
        build_img_res, error_type="security_violation", recoverable=False
    )
    assert not (allowed_dir / "bad_img").exists()

    # 4. convert_to_pdf on Linux when LibreOffice is missing
    pdf_nested_linux = allowed_dir / "pdf_fail_linux" / "deep" / "out.pdf"
    with (
        patch("platform.system", return_value="Linux"),
        patch(
            "word_mcp.core.document.subprocess.run",
            side_effect=FileNotFoundError("libreoffice not found"),
        ),
    ):
        pdf_res = await document_tools.convert_to_pdf(
            str(inside_doc), str(pdf_nested_linux)
        )
    _assert_canonical_error(pdf_res, error_type="configuration", recoverable=False)
    assert not (allowed_dir / "pdf_fail_linux").exists()

    # 5. convert_to_pdf on Windows when LibreOffice and Word bridge fail
    pdf_nested_win = allowed_dir / "pdf_fail_win" / "deep" / "out.pdf"
    with (
        patch("platform.system", return_value="Windows"),
        patch(
            "word_mcp.core.document.subprocess.run",
            side_effect=FileNotFoundError("converter not found"),
        ),
    ):
        pdf_win_res = await document_tools.convert_to_pdf(
            str(inside_doc), str(pdf_nested_win)
        )
    _assert_canonical_error(
        pdf_win_res, error_type="configuration", recoverable=False
    )
    assert not (allowed_dir / "pdf_fail_win").exists()


@pytest.mark.asyncio
async def test_valid_create_tools_create_nested_directories_at_commit(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed_dir = tmp_path / "allowed"
    allowed_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    # 1. create_document
    created_target = allowed_dir / "nest_create" / "a" / "doc.docx"
    create_res = await document_tools.create_document(str(created_target))
    assert create_res["status"] == "success"
    assert created_target.is_file()

    # 2. copy_document
    copied_target = allowed_dir / "nest_copy" / "b" / "copied.docx"
    copy_res = await document_tools.copy_document(
        str(created_target), str(copied_target)
    )
    assert copy_res["status"] == "success"
    assert copied_target.is_file()

    # 3. merge_documents
    merged_target = allowed_dir / "nest_merge" / "c" / "merged.docx"
    merge_res = await document_tools.merge_documents(
        str(merged_target), [str(created_target), str(copied_target)]
    )
    assert merge_res["status"] == "success"
    assert merged_target.is_file()

    # 4. build_document
    built_target = allowed_dir / "nest_build" / "d" / "built.docx"
    build_res = await batch_tools.build_document(
        filename=str(built_target),
        elements=[{"type": "paragraph", "text": "Built in nested dir"}],
    )
    assert build_res["status"] == "success"
    assert built_target.is_file()

    # 5. create_from_markdown
    md_target = allowed_dir / "nest_md" / "e" / "from_md.docx"
    md_res = await batch_tools.create_from_markdown(
        markdown_content="# Title\n\nBody text.",
        filename=str(md_target),
    )
    assert md_res["status"] == "success"
    assert md_target.is_file()

    # 6. convert_to_pdf (Linux LibreOffice path stages in system temp dir, commits atomically)
    pdf_target = allowed_dir / "nest_pdf" / "f" / "exported.pdf"

    def fake_lo_run(cmd: list[str], **_kwargs: Any) -> None:
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        # Verify staging dir is NOT inside the not-yet-created output directory
        assert not (allowed_dir / "nest_pdf").exists()
        src_stem = Path(cmd[-1]).stem
        (outdir / f"{src_stem}.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")

    with (
        patch("platform.system", return_value="Linux"),
        patch(
            "word_mcp.core.document.shutil.which",
            return_value="/usr/bin/libreoffice",
        ),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_lo_run),
    ):
        pdf_res = await document_tools.convert_to_pdf(
            str(created_target), str(pdf_target)
        )
    assert pdf_res["status"] == "success"
    assert pdf_target.is_file()
    assert pdf_target.read_bytes().startswith(b"%PDF-1.4")


@pytest.mark.asyncio
async def test_create_tools_reject_file_ancestor_and_readonly_ancestor(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os

    allowed_dir = tmp_path / "allowed"
    allowed_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    # Existing regular file used as an ancestor directory
    blocker_file = allowed_dir / "not_a_dir"
    blocker_file.write_text("regular file", encoding="utf-8")

    file_ancestor_target = blocker_file / "nested" / "doc.docx"
    res_file_ancestor = await document_tools.create_document(str(file_ancestor_target))
    _assert_canonical_error(
        res_file_ancestor, error_type="file_operation", recoverable=True
    )
    assert blocker_file.is_file()

    # Read-only ancestor directory (skip when running as root on POSIX)
    if os.name == "posix" and os.geteuid() != 0:
        readonly_dir = allowed_dir / "readonly_ancestor"
        readonly_dir.mkdir()
        readonly_dir.chmod(0o555)
        try:
            ro_target = readonly_dir / "nested" / "doc.docx"
            res_ro = await document_tools.create_document(str(ro_target))
            _assert_canonical_error(
                res_ro, error_type="file_operation", recoverable=True
            )
            assert not (readonly_dir / "nested").exists()
        finally:
            readonly_dir.chmod(0o755)




@pytest.mark.asyncio
async def test_copy_document_default_destination_rejects_outside_symlink_and_directory(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os

    from word_mcp.core.document import core_copy_document
    from word_mcp.exception import SecurityError, ValidationError

    allowed_dir = tmp_path / "allowed"
    outside_dir = tmp_path / "outside"
    allowed_dir.mkdir()
    outside_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    # Directory collision on derived default destination
    dir_src = allowed_dir / "folder_case.docx"
    Document().save(dir_src)
    derived_dir = allowed_dir / "folder_case_copy.docx"
    derived_dir.mkdir()

    dir_res = await document_tools.copy_document(str(dir_src))
    _assert_canonical_error(dir_res, error_type="validation", recoverable=False)
    assert sorted(p.name for p in allowed_dir.iterdir()) == [
        "folder_case.docx",
        "folder_case_copy.docx",
    ]

    with pytest.raises(ValidationError):
        core_copy_document(str(dir_src))
    assert sorted(p.name for p in allowed_dir.iterdir()) == [
        "folder_case.docx",
        "folder_case_copy.docx",
    ]

    # Outside-sandbox symlink on derived default destination
    link_src = allowed_dir / "report.docx"
    doc = Document()
    doc.add_paragraph("Source body")
    doc.save(link_src)

    outside_target = outside_dir / "secret.docx"
    outside_target.write_bytes(b"outside-sentinel")
    derived_link = allowed_dir / "report_copy.docx"
    try:
        os.symlink(outside_target, derived_link)
    except (OSError, NotImplementedError):
        pytest.skip("Symlink creation requires elevated privileges on this host")

    symlink_res = await document_tools.copy_document(str(link_src))
    _assert_canonical_error(
        symlink_res, error_type="security_violation", recoverable=False
    )
    assert outside_target.read_bytes() == b"outside-sentinel"
    assert derived_link.is_symlink()
    assert sorted(p.name for p in allowed_dir.iterdir()) == [
        "folder_case.docx",
        "folder_case_copy.docx",
        "report.docx",
        "report_copy.docx",
    ]

    with pytest.raises(SecurityError):
        core_copy_document(str(link_src))
    assert outside_target.read_bytes() == b"outside-sentinel"
    assert sorted(p.name for p in allowed_dir.iterdir()) == [
        "folder_case.docx",
        "folder_case_copy.docx",
        "report.docx",
        "report_copy.docx",
    ]


def test_create_document_copy_enforces_sandbox_and_supports_non_docx(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os

    from word_mcp.utils import create_document_copy

    allowed_dir = tmp_path / "allowed"
    outside_dir = tmp_path / "outside"
    allowed_dir.mkdir()
    outside_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    # Valid non-.docx file inside WORD_MCP_DIRS
    txt_src = allowed_dir / "notes.txt"
    txt_src.write_text("hello sandbox", encoding="utf-8")
    ok, msg, copied_path = create_document_copy(str(txt_src))
    assert ok is True
    assert copied_path is not None
    expected_txt_copy = allowed_dir / "notes_copy.txt"
    assert Path(copied_path).resolve() == expected_txt_copy.resolve()
    assert expected_txt_copy.read_text(encoding="utf-8") == "hello sandbox"
    assert str(expected_txt_copy.resolve()) in msg

    # Empty destination string rejected without fallback
    ok_empty, msg_empty, path_empty = create_document_copy(str(txt_src), "")
    assert ok_empty is False
    assert path_empty is None
    assert msg_empty

    # Outside-sandbox source rejected
    outside_src = outside_dir / "secret.txt"
    outside_src.write_text("secret", encoding="utf-8")
    ok_out_src, _, path_out_src = create_document_copy(str(outside_src))
    assert ok_out_src is False
    assert path_out_src is None

    # Outside-sandbox explicit destination rejected
    ok_out_dst, _, path_out_dst = create_document_copy(
        str(txt_src), str(outside_dir / "escape.txt")
    )
    assert ok_out_dst is False
    assert path_out_dst is None
    assert not (outside_dir / "escape.txt").exists()

    # Derived destination is a directory -> rejected without temp files
    dir_src = allowed_dir / "doc.docx"
    Document().save(dir_src)
    (allowed_dir / "doc_copy.docx").mkdir()
    before_entries = sorted(p.name for p in allowed_dir.iterdir())
    ok_dir, _, path_dir = create_document_copy(str(dir_src))
    assert ok_dir is False
    assert path_dir is None
    assert sorted(p.name for p in allowed_dir.iterdir()) == before_entries

    # Derived destination is an outside-sandbox symlink -> rejected without temp files
    link_src = allowed_dir / "linked.docx"
    Document().save(link_src)
    outside_target = outside_dir / "target.docx"
    outside_target.write_bytes(b"untouched")
    derived_link = allowed_dir / "linked_copy.docx"
    try:
        os.symlink(outside_target, derived_link)
    except (OSError, NotImplementedError):
        pytest.skip("Symlink creation requires elevated privileges on this host")

    before_link_entries = sorted(p.name for p in allowed_dir.iterdir())
    ok_link, _, path_link = create_document_copy(str(link_src))
    assert ok_link is False
    assert path_link is None
    assert outside_target.read_bytes() == b"untouched"
    assert sorted(p.name for p in allowed_dir.iterdir()) == before_link_entries




def _write_high_ratio_ooxml_bomb(path: Path) -> None:
    """Create a structurally valid .docx containing a >100x compression ratio entry."""
    import zipfile

    base_path = path.with_suffix(".seed.docx")
    Document().save(base_path)
    with (
        zipfile.ZipFile(base_path, "r") as src,
        zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as dst,
    ):
        for item in src.infolist():
            dst.writestr(item, src.read(item.filename))
        dst.writestr("word/media/bomb.bin", b"A" * (2 * 1024 * 1024))
    base_path.unlink()


def test_document_context_enforces_ooxml_preflight_in_read_and_write_modes(
    tmp_path: Path,
) -> None:
    from word_mcp.exception import DocumentProcessingError

    bomb_path = tmp_path / "bomb.docx"
    _write_high_ratio_ooxml_bomb(bomb_path)

    corrupt_path = tmp_path / "corrupt.docx"
    corrupt_path.write_bytes(b"not-a-zip-archive")

    for target in (bomb_path, corrupt_path):
        for mode in ("read", "write"):
            with patch(
                "word_mcp.core.document_context.Document",
                side_effect=AssertionError("Document() must not be called"),
            ):
                with pytest.raises(DocumentProcessingError):
                    with document_context(target, mode=mode):
                        pass


@pytest.mark.asyncio
async def test_batch_create_tools_reject_zip_bombs_and_malformed_archives_before_open(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import zipfile

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    bomb_path = tmp_path / "valid_bomb.docx"
    _write_high_ratio_ooxml_bomb(bomb_path)
    bomb_bytes = bomb_path.read_bytes()

    corrupt_path = tmp_path / "corrupt.docx"
    corrupt_bytes = b"not-a-docx-at-all"
    corrupt_path.write_bytes(corrupt_bytes)

    missing_parts_path = tmp_path / "missing_parts.docx"
    with zipfile.ZipFile(missing_parts_path, "w") as zf:
        zf.writestr("notes.txt", "missing ooxml parts")
    missing_parts_bytes = missing_parts_path.read_bytes()

    for target, original_bytes in (
        (bomb_path, bomb_bytes),
        (corrupt_path, corrupt_bytes),
        (missing_parts_path, missing_parts_bytes),
    ):
        with patch(
            "word_mcp.core.document_context.Document",
            side_effect=AssertionError("Document() must not be called"),
        ):
            build_res = await batch_tools.build_document(
                filename=str(target),
                elements=[{"type": "paragraph", "text": "Should be rejected"}],
            )
            _assert_canonical_error(
                build_res, error_type="document_processing", recoverable=True
            )
            assert target.read_bytes() == original_bytes

            md_res = await batch_tools.create_from_markdown(
                filename=str(target),
                markdown_content="# Should be rejected",
            )
            _assert_canonical_error(
                md_res, error_type="document_processing", recoverable=True
            )
            assert target.read_bytes() == original_bytes

    # Non-existent targets and valid existing .docx files continue to succeed
    new_build = tmp_path / "new_build.docx"
    res_new_build = await batch_tools.build_document(
        filename=str(new_build),
        elements=[{"type": "paragraph", "text": "Initial paragraph"}],
    )
    assert res_new_build["status"] == "success"
    assert res_new_build["total_elements"] == 1
    assert res_new_build["filename"] == str(new_build)

    res_existing_build = await batch_tools.build_document(
        filename=str(new_build),
        elements=[{"type": "paragraph", "text": "Appended paragraph"}],
    )
    assert res_existing_build["status"] == "success"
    assert res_existing_build["total_elements"] == 1

    new_md = tmp_path / "new_md.docx"
    res_new_md = await batch_tools.create_from_markdown(
        filename=str(new_md),
        markdown_content="# First Heading",
    )
    assert res_new_md["status"] == "success"
    assert res_new_md["total_elements"] >= 1

    res_existing_md = await batch_tools.create_from_markdown(
        filename=str(new_md),
        markdown_content="## Second Heading",
    )
    assert res_existing_md["status"] == "success"
    assert res_existing_md["total_elements"] >= 1


@pytest.mark.asyncio
async def test_overwrite_tools_replace_corrupt_targets_without_ooxml_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    source_doc = tmp_path / "source.docx"
    doc = Document()
    doc.add_paragraph("Valid source content")
    doc.save(source_doc)

    corrupt_create = tmp_path / "corrupt_create.docx"
    corrupt_create.write_bytes(b"corrupt-bytes")
    create_res = await document_tools.create_document(str(corrupt_create))
    assert create_res["status"] == "success"
    assert Document(corrupt_create) is not None

    corrupt_copy = tmp_path / "corrupt_copy.docx"
    corrupt_copy.write_bytes(b"corrupt-bytes")
    copy_res = await document_tools.copy_document(str(source_doc), str(corrupt_copy))
    assert copy_res["status"] == "success"
    assert [p.text for p in Document(corrupt_copy).paragraphs] == [
        "Valid source content"
    ]

    corrupt_merge = tmp_path / "corrupt_merge.docx"
    corrupt_merge.write_bytes(b"corrupt-bytes")
    merge_res = await document_tools.merge_documents(
        str(corrupt_merge), [str(source_doc)]
    )
    assert merge_res["status"] == "success"
    assert "Valid source content" in [
        p.text for p in Document(corrupt_merge).paragraphs
    ]




@pytest.mark.asyncio
async def test_policy_size_bounds_for_images_and_shallow_docx(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from word_mcp.validation.document_validators import (
        MAX_IMAGE_BYTES,
        MAX_UNCOMPRESSED_BYTES,
    )

    allowed_dir = tmp_path / "allowed"
    outside_dir = tmp_path / "outside"
    allowed_dir.mkdir()
    outside_dir.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed_dir))

    doc_path = allowed_dir / "target.docx"
    Document().save(doc_path)

    # Sparse > 25 MiB image inside sandbox
    oversized_img = allowed_dir / "huge.png"
    with open(oversized_img, "wb") as f:
        f.write(b"\x89PNG\r\n\x1a\n")
        f.seek(MAX_IMAGE_BYTES)
        f.write(b"\x00")
    assert oversized_img.stat().st_size == MAX_IMAGE_BYTES + 1

    # Sparse > 25 MiB image outside sandbox must fail with security_violation before stat
    outside_huge = outside_dir / "outside_huge.png"
    with open(outside_huge, "wb") as f:
        f.seek(MAX_IMAGE_BYTES)
        f.write(b"\x00")

    outside_res = await content_tools.add_picture(str(doc_path), str(outside_huge))
    _assert_canonical_error(
        outside_res, error_type="security_violation", recoverable=False
    )

    with patch("word_mcp.core.content.core_add_picture") as mock_core_pic:
        pic_res = await content_tools.add_picture(str(doc_path), str(oversized_img))
        _assert_canonical_error(
            pic_res, error_type="document_processing", recoverable=True
        )
        mock_core_pic.assert_not_called()

    batch_res = await batch_tools.build_document(
        filename=str(allowed_dir / "batch_huge.docx"),
        elements=[{"type": "image", "path": str(oversized_img)}],
    )
    _assert_canonical_error(
        batch_res, error_type="document_processing", recoverable=True
    )

    # Sparse > 100 MiB .docx rejected by FILE_READ_SHALLOW and FILE_WRITE_SHALLOW
    oversized_docx = allowed_dir / "huge_enc.docx"
    with open(oversized_docx, "wb") as f:
        f.seek(MAX_UNCOMPRESSED_BYTES)
        f.write(b"\x00")
    assert oversized_docx.stat().st_size == MAX_UNCOMPRESSED_BYTES + 1

    verify_res = await protection_tools.verify_document(str(oversized_docx))
    _assert_canonical_error(
        verify_res, error_type="document_processing", recoverable=True
    )

    unprotect_res = await protection_tools.unprotect_document(
        str(oversized_docx), "pw123"
    )
    _assert_canonical_error(
        unprotect_res, error_type="document_processing", recoverable=True
    )


@pytest.mark.asyncio
async def test_image_header_validation_rejects_non_image_and_allows_supported_formats(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    doc_path = tmp_path / "img_target.docx"
    Document().save(doc_path)

    # Empirical PoC 6: 10 MiB non-image binary file rejected immediately with validation error
    fake_bin = tmp_path / "poc6_10mib.bin"
    with open(fake_bin, "wb") as f:
        f.write(b"\x00\x01\x02\x03NOT_AN_IMAGE")
        f.seek(10 * 1024 * 1024 - 1)
        f.write(b"\x00")

    pic_res = await content_tools.add_picture(str(doc_path), str(fake_bin))
    _assert_canonical_error(pic_res, error_type="validation", recoverable=False)
    assert "supported image" in pic_res["message"].lower()

    batch_res = await batch_tools.build_document(
        filename=str(tmp_path / "batch_fake.docx"),
        elements=[{"type": "image", "path": str(fake_bin)}],
    )
    _assert_canonical_error(batch_res, error_type="validation", recoverable=False)

    # Supported formats (PNG, JPEG, GIF, BMP, TIFF) pass header validation and embed cleanly
    for ext, fmt in (
        (".png", "PNG"),
        (".jpg", "JPEG"),
        (".gif", "GIF"),
        (".bmp", "BMP"),
        (".tiff", "TIFF"),
    ):
        img_file = tmp_path / f"valid{ext}"
        Image.new("RGB", (8, 8), color="green").save(img_file, format=fmt)
        ok = await content_tools.add_picture(str(doc_path), str(img_file), width=1.0)
        assert ok["status"] == "success", f"Failed for {fmt}: {ok}"


@pytest.mark.asyncio
async def test_unprotect_document_rejects_encrypted_zip_bomb_and_preserves_original(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import zipfile

    import msoffcrypto

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    raw_bomb = tmp_path / "raw_bomb.docx"
    Document().save(raw_bomb)
    with zipfile.ZipFile(raw_bomb, "a", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/bomb.xml", "A" * (2 * 1024 * 1024))

    enc_bomb = tmp_path / "enc_bomb.docx"
    with open(raw_bomb, "rb") as src_f, open(enc_bomb, "wb") as out_f:
        office_file = msoffcrypto.OfficeFile(src_f)
        office_file.encrypt("BombSecret1!", out_f)
    raw_bomb.unlink()

    original_bytes = enc_bomb.read_bytes()

    res = await protection_tools.unprotect_document(str(enc_bomb), "BombSecret1!")
    _assert_canonical_error(res, error_type="document_processing", recoverable=True)

    # Original encrypted file must remain untouched and no temp files left behind
    assert enc_bomb.read_bytes() == original_bytes
    leftovers = [p for p in tmp_path.iterdir() if p.name != "enc_bomb.docx"]
    assert leftovers == []


@pytest.mark.asyncio
async def test_streamed_crypto_bounded_writer_and_verify_without_decrypt(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import io

    import msoffcrypto

    from word_mcp.core.protection import _BoundedBinaryWriter
    from word_mcp.exception import DocumentProcessingError

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    # _BoundedBinaryWriter enforces max_bytes strictly
    sink = io.BytesIO()
    writer = _BoundedBinaryWriter(sink, max_bytes=10)
    assert writer.write(b"12345") == 5
    assert writer.write(b"67890") == 5
    with pytest.raises(DocumentProcessingError, match="maximum allowed size"):
        writer.write(b"X")
    assert sink.getvalue() == b"1234567890"

    doc_path = tmp_path / "streamed.docx"
    doc = Document()
    doc.add_paragraph("Streamed secret payload")
    doc.save(doc_path)

    # Verify encrypt streams to a real file handle, not io.BytesIO
    orig_office_file = msoffcrypto.OfficeFile
    encrypt_outfiles: list[object] = []
    decrypt_outfiles: list[object] = []
    verify_load_key_calls: list[dict[str, object]] = []
    verify_decrypt_called = False

    class _SpyOfficeFile:
        def __init__(self, inner: Any) -> None:
            self._inner = inner

        def is_encrypted(self) -> bool:
            return bool(self._inner.is_encrypted())

        def encrypt(self, password: str, outfile: Any) -> Any:
            encrypt_outfiles.append(outfile)
            return self._inner.encrypt(password=password, outfile=outfile)

        def load_key(self, *args: Any, **kwargs: Any) -> Any:
            verify_load_key_calls.append(kwargs)
            return self._inner.load_key(*args, **kwargs)

        def decrypt(self, outfile: Any, *args: Any, **kwargs: Any) -> Any:
            nonlocal verify_decrypt_called
            verify_decrypt_called = True
            decrypt_outfiles.append(outfile)
            return self._inner.decrypt(outfile=outfile, *args, **kwargs)

    with patch(
        "msoffcrypto.OfficeFile",
        side_effect=lambda f: _SpyOfficeFile(orig_office_file(f)),
    ):
        enc_res = await protection_tools.protect_document(str(doc_path), "StreamPw1!")
        assert enc_res["status"] == "success"
        assert len(encrypt_outfiles) == 1
        assert not isinstance(encrypt_outfiles[0], io.BytesIO)

        verify_decrypt_called = False
        verify_load_key_calls.clear()
        ver_ok = await protection_tools.verify_document(
            str(doc_path), password="StreamPw1!"
        )
        assert ver_ok["status"] == "success"
        assert ver_ok["success"] is True
        assert verify_decrypt_called is False
        assert verify_load_key_calls == [
            {"password": "StreamPw1!", "verify_password": True}
        ]

        verify_decrypt_called = False
        ver_bad = await protection_tools.verify_document(
            str(doc_path), password="WrongPw"
        )
        assert ver_bad["status"] == "success"
        assert ver_bad["success"] is False
        assert verify_decrypt_called is False

        unp_res = await protection_tools.unprotect_document(str(doc_path), "StreamPw1!")
        assert unp_res["status"] == "success"
        assert len(decrypt_outfiles) == 1
        assert isinstance(decrypt_outfiles[0], _BoundedBinaryWriter)

    assert Document(doc_path).paragraphs[0].text == "Streamed secret payload"




def test_atomic_write_target_cleans_up_on_base_exception_and_readonly_replace_failure(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os
    import stat

    from word_mcp.core import document_context as dc_mod
    from word_mcp.exception import FileOperationError

    doc_path = tmp_path / "target.docx"
    doc = Document()
    doc.add_paragraph("Original")
    doc.save(doc_path)

    # 1. BaseException inside context body removes temp file and propagates.
    with pytest.raises(KeyboardInterrupt):
        with atomic_write_target(doc_path) as tmp_target:
            tmp_target.write_bytes(b"interrupted")
            raise KeyboardInterrupt("cancel")

    assert [p.name for p in tmp_path.iterdir()] == ["target.docx"]

    # 2. BaseException during initial os.close(fd) still closes fd and unlinks temp file.
    real_close = os.close
    close_calls: list[int] = []

    def flaky_close(fd: int) -> None:
        close_calls.append(fd)
        if len(close_calls) == 1:
            raise KeyboardInterrupt("interrupt during close")
        real_close(fd)

    monkeypatch.setattr(dc_mod.os, "close", flaky_close)
    with pytest.raises(KeyboardInterrupt, match="interrupt during close"):
        with atomic_write_target(doc_path):
            pass

    assert len(close_calls) == 2
    assert [p.name for p in tmp_path.iterdir()] == ["target.docx"]
    monkeypatch.setattr(dc_mod.os, "close", real_close)

    # 3. Read-only target + os.replace PermissionError calls os.chmod with owner write before unlink.
    doc_path.chmod(stat.S_IRUSR | stat.S_IRGRP | stat.S_IROTH)
    chmod_calls: list[tuple[Path, int]] = []
    real_chmod = os.chmod

    def tracking_chmod(path: str | os.PathLike[str], mode: int) -> None:
        chmod_calls.append((Path(path), mode))
        real_chmod(path, mode)

    def failing_replace(
        src: str | os.PathLike[str], dst: str | os.PathLike[str]
    ) -> None:
        raise PermissionError("target is read-only or locked")

    monkeypatch.setattr(dc_mod.os, "chmod", tracking_chmod)
    monkeypatch.setattr(dc_mod.os, "replace", failing_replace)

    try:
        with pytest.raises(FileOperationError, match="Cannot replace target file"):
            with atomic_write_target(doc_path) as tmp_target:
                tmp_target.write_bytes(b"new data")

        assert any(
            path != doc_path and bool(mode & stat.S_IWUSR) for path, mode in chmod_calls
        )
        assert [p.name for p in tmp_path.iterdir()] == ["target.docx"]
    finally:
        real_chmod(doc_path, stat.S_IRUSR | stat.S_IWUSR)


def test_create_document_copy_cleans_up_on_base_exception_and_file_operation_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import os

    from word_mcp.core import document_context as dc_mod
    from word_mcp.utils import document_utils

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    src_path = tmp_path / "source.docx"
    dst_path = tmp_path / "dest.docx"
    Document().save(src_path)

    # BaseException propagates and leaves no orphaned temp files.
    def interrupt_copy(src: str, dst: str) -> str:
        raise KeyboardInterrupt("cancelled copy")

    with monkeypatch.context() as mp:
        mp.setattr(document_utils.shutil, "copy2", interrupt_copy)
        with pytest.raises(KeyboardInterrupt, match="cancelled copy"):
            document_utils.create_document_copy(str(src_path), str(dst_path))

    assert [p.name for p in tmp_path.iterdir()] == ["source.docx"]

    # PermissionError during os.replace is mapped to FileOperationError and returned as tuple.
    def locked_replace(
        src: str | os.PathLike[str], dst: str | os.PathLike[str]
    ) -> None:
        raise PermissionError("locked destination")

    monkeypatch.setattr(dc_mod.os, "replace", locked_replace)
    ok, msg, copied = document_utils.create_document_copy(str(src_path), str(dst_path))
    assert ok is False
    assert "locked destination" in msg
    assert copied is None
    assert [p.name for p in tmp_path.iterdir()] == ["source.docx"]


    for payload in (
        read_res,
        traversal_res,
        copy_res,
        merge_res,
        pdf_res,
        pic_res,
        list_res,
        batch_img_res,
    ):
        serialized = (
            f"{payload['message']} {payload['suggestion']} {payload.get('details', '')}"
        )
        assert str(tmp_path) not in serialized
        assert str(allowed_dir) not in serialized
        assert str(outside_dir) not in serialized
        assert "WORD_MCP_DIRS" in payload["suggestion"]
        serialized = f"{res['message']} {res['suggestion']} {res.get('details', '')}"
        assert str(tmp_path) not in serialized
        assert "attacker.example" not in serialized
        assert r"\pipe" not in serialized
        assert r"C:\temp" not in serialized
        assert "WORD_MCP_DIRS" in res["suggestion"]
        serialized = f"{res['message']} {res['suggestion']} {res.get('details', '')}"
        assert str(tmp_path) not in serialized
    serialized = f"{res['message']} {res['suggestion']} {res.get('details', '')}"
    assert str(tmp_path) not in serialized
    assert "linked.protection" in res["message"]


def test_path_redaction_windows_unc_and_posix_patterns(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from word_mcp.utils.path_redaction import redact_path, sanitize_text

    allowed = tmp_path / "sandbox"
    allowed.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))

    assert redact_path(allowed / "nested" / "report.docx") == "nested/report.docx"
    assert redact_path(allowed) == "<sandbox>"
    assert redact_path(tmp_path / "outside" / "secret.docx") == "secret.docx"
    assert (
        redact_path(r"C:\Users\alice\Private\secret.docx", allowed_dirs=[str(allowed)])
        == "secret.docx"
    )
    assert (
        redact_path(r"C:\Work\Docs\sub\memo.docx", allowed_dirs=[r"C:\Work\Docs"])
        == "sub/memo.docx"
    )
    assert (
        redact_path(r"\\server\share\folder\secret.docx", allowed_dirs=[str(allowed)])
        == "secret.docx"
    )
    assert (
        redact_path(r"\\.\pipe\word_mcp_probe", allowed_dirs=[str(allowed)])
        == "word_mcp_probe"
    )

    raw_err = (
        f"[Errno 13] Permission denied: '{allowed / '.report.tmp123.docx'}' "
        f"-> '{tmp_path / 'outside' / 'secret.docx'}' and C:\\Users\\alice\\doc.docx"
    )
    cleaned = sanitize_text(raw_err, allowed_dirs=[str(allowed)])
    assert str(tmp_path) not in cleaned
    assert str(allowed) not in cleaned
    assert r"C:\Users\alice" not in cleaned
    assert "secret.docx" in cleaned
    assert "doc.docx" in cleaned


def test_server_instructions_and_debug_logs_omit_raw_word_mcp_dirs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import io
    from contextlib import redirect_stderr

    dir_a = tmp_path / "vault_alpha"
    dir_b = tmp_path / "vault_beta"
    dir_a.mkdir()
    dir_b.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", f"{dir_a},{dir_b}")
    monkeypatch.setenv("WORD_MCP_LOG_LEVEL", "DEBUG")

    stderr_buf = io.StringIO()
    with redirect_stderr(stderr_buf):
        server = create_server()

    instructions = server.instructions or ""
    logs = stderr_buf.getvalue()

    for forbidden in (
        str(tmp_path),
        str(dir_a),
        str(dir_b),
        "vault_alpha",
        "vault_beta",
    ):
        assert forbidden not in instructions
        assert forbidden not in logs
    assert "2 configured WORD_MCP_DIRS directories" in instructions
    assert "Configured WORD_MCP_DIRS count: 2" in logs


def test_dev_mode_error_logs_redact_host_paths_in_messages_and_tracebacks(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import io
    from contextlib import redirect_stderr

    from word_mcp.exception.exception_tools import ExceptionTool
    from word_mcp.utils.logging_config import configure_logging

    allowed = tmp_path / "allowed"
    outside = tmp_path / "private_outside"
    allowed.mkdir()
    outside.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))
    monkeypatch.setenv("WORD_MCP_DEV_MODE", "true")

    secret_file = outside / "confidential.docx"
    stderr_buf = io.StringIO()
    with redirect_stderr(stderr_buf):
        configure_logging()
        try:
            raise PermissionError(f"[Errno 13] Permission denied: '{secret_file}'")
        except PermissionError as exc:
            payload = ExceptionTool.handle_error(
                exc,
                filename=str(secret_file),
                operation="save_document",
                details={"path": str(secret_file)},
            )

    logs = stderr_buf.getvalue()
    serialized = (
        f"{payload['message']} {payload['suggestion']} {payload.get('details', '')}"
    )

    for forbidden in (str(tmp_path), str(allowed), str(outside), "private_outside"):
        assert forbidden not in serialized
        assert forbidden not in logs
    assert "confidential.docx" in payload["message"]
    assert payload["details"]["path"] == "confidential.docx"
    assert "Traceback (most recent call last):" in logs
    assert "PermissionError" in logs
    assert "save_document" in logs
    assert "confidential.docx" in logs


def test_core_context_protection_and_pdf_errors_redact_host_paths(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from word_mcp.core.document import core_convert_to_pdf
    from word_mcp.core.protection import _read_protection_metadata
    from word_mcp.exception import (
        DocumentProcessingError,
        ExceptionTool,
        FileOperationError,
    )

    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    # 1. atomic_write_target missing parent & os.replace PermissionError
    missing_target = tmp_path / "missing_parent" / "out.docx"
    with pytest.raises(FileOperationError) as missing_exc:
        with atomic_write_target(missing_target):
            pass
    assert str(tmp_path) not in str(missing_exc.value)
    assert "missing_parent" in str(missing_exc.value)

    locked_target = tmp_path / "locked.docx"
    Document().save(locked_target)
    with patch(
        "os.replace",
        side_effect=PermissionError(
            f"[WinError 32] locked: '{tmp_path / '.locked.abc.docx'}' -> '{locked_target}'"
        ),
    ):
        with pytest.raises(FileOperationError) as replace_exc:
            with atomic_write_target(locked_target) as tmp_target:
                tmp_target.write_bytes(b"data")
    replace_payload = ExceptionTool.handle_error(
        replace_exc.value, filename=str(locked_target)
    )
    assert str(tmp_path) not in replace_payload["message"]
    assert "locked.docx" in replace_payload["message"]

    # 2. document_context missing file & invalid docx
    with pytest.raises(DocumentProcessingError) as ctx_missing:
        with document_context(tmp_path / "absent.docx", mode="read"):
            pass
    assert str(tmp_path) not in str(ctx_missing.value)
    assert "absent.docx" in str(ctx_missing.value)

    # 3. protection.py oversized sidecar metadata
    oversized_meta = tmp_path / "huge.protection"
    oversized_meta.write_bytes(b"x" * (65 * 1024))
    with pytest.raises(DocumentProcessingError) as meta_exc:
        _read_protection_metadata(oversized_meta)
    assert str(tmp_path) not in str(meta_exc.value)
    assert "huge.protection" in str(meta_exc.value)

    # 4. core_convert_to_pdf LibreOffice error redaction
    pdf_src = tmp_path / "report.docx"
    Document().save(pdf_src)
    with (
        patch("platform.system", return_value="Linux"),
        patch(
            "subprocess.run",
            side_effect=FileNotFoundError(
                f"libreoffice failed for '{pdf_src}' in '{tmp_path}'"
            ),
        ),
        patch.dict("sys.modules", {"docx2pdf": None}),
    ):
        with pytest.raises(Exception) as pdf_exc:
            core_convert_to_pdf(str(pdf_src))
    pdf_payload = ExceptionTool.handle_error(pdf_exc.value, filename=str(pdf_src))
    assert str(tmp_path) not in pdf_payload["message"]
    assert "report.docx" in pdf_payload["message"]
