"""Behavioral tests for sandbox enforcement, OperationError unification, atomic I/O, and compound dispatch."""

from __future__ import annotations

from pathlib import Path
from typing import Any
from unittest.mock import patch

import docx as real_docx
import pytest
from docx import Document
from fastmcp.exceptions import ToolError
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
        _assert_canonical_error(res, error_type="validation", recoverable=False)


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
    _assert_canonical_error(empty_props, error_type="validation", recoverable=False)

    empty_sections = await protection_tools.add_restricted_editing(
        str(doc_path), "pw", []
    )
    _assert_canonical_error(empty_sections, error_type="validation", recoverable=False)

    not_found_replace = await content_tools.search_and_replace(
        str(doc_path), "absent_token", "replacement"
    )
    _assert_canonical_error(
        not_found_replace, error_type="validation", recoverable=False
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
    _assert_canonical_error(conflict_batch, error_type="validation", recoverable=False)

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
    _assert_canonical_error(bad_unprotect, error_type="validation", recoverable=False)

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

    with pytest.raises(ToolError, match="not both"):
        await _call_tool(
            server,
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

    with pytest.raises(ToolError, match="Invalid type for 'level'"):
        await _call_tool(
            server,
            "word_content",
            {
                "action": "add_heading",
                "params": {"filename": str(doc_path), "text": "Title", "level": True},
            },
        )

    with pytest.raises(ToolError, match="Invalid type for 'width'"):
        await _call_tool(
            server,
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
    _assert_canonical_error(bad_img_nul, error_type="validation", recoverable=False)

    missing_img = await batch_tools.build_document(
        filename=str(tmp_path / "out2.docx"),
        elements=[{"type": "image", "path": str(tmp_path / "missing.png")}],
    )
    _assert_canonical_error(missing_img, error_type="file_not_found", recoverable=False)

    pos_conflict = await batch_tools.build_document(
        str(tmp_path / "a.docx"),
        file_path=str(tmp_path / "b.docx"),
    )
    _assert_canonical_error(pos_conflict, error_type="validation", recoverable=False)

    dir_as_docx = tmp_path / "folder.docx"
    dir_as_docx.mkdir()
    dir_read = await document_tools.get_document_text(str(dir_as_docx))
    _assert_canonical_error(dir_read, error_type="validation", recoverable=False)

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
        _assert_canonical_error(res, error_type="validation", recoverable=False)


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
        _assert_canonical_error(bad, error_type="validation", recoverable=False)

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
    _assert_canonical_error(bad_table, error_type="validation", recoverable=False)

    bad_fn = await footnote_tools.customize_footnote_style(
        str(doc_path), start_number=100_000
    )
    _assert_canonical_error(bad_fn, error_type="validation", recoverable=False)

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
    assert calls == [{"transport": "stdio"}]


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
