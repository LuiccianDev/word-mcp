"""Tests for document protection and PBKDF2 password hashing."""

import os
from contextlib import contextmanager
from pathlib import Path

import pytest
from docx import Document

from word_mcp.core import document_context as document_context_module
from word_mcp.core.protection import (
    MAX_METADATA_BYTES,
    _read_protection_metadata,
    core_add_protection_info,
    core_verify_document_protection,
    hash_password,
    verify_password,
)
from word_mcp.exception import (
    DocumentProcessingError,
    FileOperationError,
    SecurityError,
)
from word_mcp.exception.unprotect import remove_protection_info
from word_mcp.tools import protection_tools
from word_mcp.tools.protection_tools import (
    add_digital_signature,
    add_restricted_editing,
    protect_document,
    unprotect_document,
    verify_document,
)


class TestPasswordHashing:
    """Test PBKDF2 password hashing and verification."""

    def test_hash_password_format_and_salt_uniqueness(self):
        pwd = "SecretPassword123!"
        hash1 = hash_password(pwd)
        hash2 = hash_password(pwd)

        assert hash1.startswith("pbkdf2_sha256$")
        assert hash2.startswith("pbkdf2_sha256$")
        # Different salts must yield different hashes
        assert hash1 != hash2

    def test_verify_password_success(self):
        pwd = "MyStrongPassword#2026"
        hashed = hash_password(pwd)
        assert verify_password(pwd, hashed) is True

    def test_verify_password_failure(self):
        pwd = "MyStrongPassword#2026"
        hashed = hash_password(pwd)
        assert verify_password("WrongPassword", hashed) is False

    def test_verify_password_edge_cases(self):
        assert verify_password("", "pbkdf2_sha256$100000$salt$hash") is False
        assert verify_password("pwd", "") is False
        assert verify_password("pwd", "invalid_format") is False
        assert verify_password("pwd", "pbkdf2_sha256$invalid_int$salt$hash") is False
        assert verify_password("pwd", "sha256$somehash") is False


class TestRestrictedEditingProtection:
    """Test restricted editing workflow with secure password hashing."""

    @pytest.mark.asyncio
    async def test_restricted_editing_flow(self, tmp_path):
        doc_file = tmp_path / "test_doc.docx"
        doc = Document()
        doc.add_paragraph("Section 1 content")
        doc.add_paragraph("Section 2 content")
        doc.save(str(doc_file))

        # Add restricted editing with password
        res = await add_restricted_editing(
            filename=str(doc_file),
            password="RestrictedPassword456",
            editable_sections=["Section 1"],
        )
        assert res["status"] == "success"
        assert res["success"] is True

        # Verify protection with correct password
        is_valid, msg = core_verify_document_protection(
            str(doc_file), password="RestrictedPassword456"
        )
        assert is_valid is True
        assert "restricted" in msg

        # Verify protection with incorrect password
        is_valid, msg = core_verify_document_protection(
            str(doc_file), password="IncorrectPassword"
        )
        assert is_valid is False
        assert msg == "Incorrect password"

    def test_remove_protection_info_flow(self, tmp_path):
        doc_file = tmp_path / "test_unprotect.docx"
        doc = Document()
        doc.add_paragraph("Sample content")
        doc.save(str(doc_file))

        pwd = "UnprotectKey789"
        hashed = hash_password(pwd)
        core_add_protection_info(
            str(doc_file),
            protection_type="restricted",
            password_hash=hashed,
            sections=["Intro"],
        )

        metadata_file = tmp_path / "test_unprotect.protection"
        assert metadata_file.exists()

        # Try removing with wrong password
        success, msg = remove_protection_info(str(doc_file), password="Wrong")
        assert success is False
        assert msg == "Incorrect password"
        assert metadata_file.exists()

        # Remove with correct password
        success, msg = remove_protection_info(str(doc_file), password=pwd)
        assert success is True
        assert "successfully" in msg
        assert not metadata_file.exists()


class TestProtectionSidecarLifecycle:
    """Test sidecar cleanup on unprotect_document and remove_protection_info."""

    @pytest.mark.asyncio
    async def test_unprotect_document_removes_stale_sidecar(self, tmp_path: Path):
        doc_file = tmp_path / "protected.docx"
        doc = Document()
        doc.add_paragraph("Confidential payload")
        doc.save(str(doc_file))

        pwd = "SidecarPassword123!"
        core_add_protection_info(
            str(doc_file),
            protection_type="password",
            password_hash=hash_password(pwd),
            raw_password=pwd,
        )

        metadata_file = tmp_path / "protected.protection"
        assert metadata_file.exists()

        before = await verify_document(str(doc_file), password=pwd)
        assert before["status"] == "success"
        assert before["success"] is True

        res = await unprotect_document(str(doc_file), password=pwd)
        assert res["status"] == "success"
        assert res["success"] is True
        assert not metadata_file.exists()

        after = await verify_document(str(doc_file))
        assert after["status"] == "success"
        assert after["success"] is False
        assert after["message"] == "Document is not protected"

        reopened = Document(str(doc_file))
        assert [p.text for p in reopened.paragraphs] == ["Confidential payload"]

    @pytest.mark.asyncio
    async def test_unprotect_document_without_sidecar_succeeds(self, tmp_path: Path):
        doc_file = tmp_path / "encrypted_only.docx"
        doc = Document()
        doc.add_paragraph("Encrypted content")
        doc.save(str(doc_file))

        pwd = "EncryptOnly123!"
        enc_res = await protect_document(str(doc_file), pwd)
        assert enc_res["status"] == "success"
        assert not (tmp_path / "encrypted_only.protection").exists()

        unenc_res = await unprotect_document(str(doc_file), pwd)
        assert unenc_res["status"] == "success"
        assert unenc_res["success"] is True

    @pytest.mark.asyncio
    async def test_unprotect_document_rejects_symlink_sidecar(self, tmp_path: Path):
        doc_file = tmp_path / "symlinked.docx"
        Document().save(str(doc_file))

        pwd = "SymlinkPassword123!"
        await protect_document(str(doc_file), pwd)

        outside_target = tmp_path.parent / "outside_sidecar.json"
        outside_target.write_text('{"type": "password"}', encoding="utf-8")
        meta_link = tmp_path / "symlinked.protection"
        try:
            os.symlink(outside_target, meta_link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlink creation requires elevated privileges on this host")

        res = await unprotect_document(str(doc_file), pwd)
        assert res["status"] == "error"
        assert res["error_type"] == "security_violation"
        assert res["recoverable"] is False
        assert outside_target.exists()

    def test_remove_protection_info_with_true_encryption(self, tmp_path: Path):
        doc_file = tmp_path / "true_enc.docx"
        doc = Document()
        doc.add_paragraph("Encrypted body")
        doc.save(str(doc_file))

        pwd = "TrueEncPassword123!"
        core_add_protection_info(
            str(doc_file),
            protection_type="password",
            password_hash=hash_password(pwd),
            raw_password=pwd,
        )
        metadata_file = tmp_path / "true_enc.protection"
        assert metadata_file.exists()

        success, msg = remove_protection_info(str(doc_file), password=pwd)
        assert success is True
        assert "successfully" in msg
        assert not metadata_file.exists()

        reopened = Document(str(doc_file))
        assert [p.text for p in reopened.paragraphs] == ["Encrypted body"]


class TestSignatureWriteOrderingAndRollback:
    """Test atomic ordering and rollback in add_digital_signature."""

    @pytest.mark.asyncio
    async def test_signature_sidecar_failure_leaves_docx_unchanged(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        doc_file = tmp_path / "contract.docx"
        doc = Document()
        doc.add_paragraph("Original clause")
        doc.save(str(doc_file))

        def fail_sidecar(*args, **kwargs):
            raise FileOperationError("Simulated sidecar write failure")

        monkeypatch.setattr(protection_tools, "core_add_protection_info", fail_sidecar)

        res = await add_digital_signature(str(doc_file), "Alice", reason="Approval")
        assert res["status"] == "error"
        assert res["error_type"] == "file_operation"
        assert not (tmp_path / "contract.protection").exists()

        reopened = Document(str(doc_file))
        assert [p.text for p in reopened.paragraphs] == ["Original clause"]

    @pytest.mark.asyncio
    async def test_signature_docx_save_failure_unlinks_new_sidecar(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        doc_file = tmp_path / "new_sig.docx"
        doc = Document()
        doc.add_paragraph("Original clause")
        doc.save(str(doc_file))

        real_atomic_write = document_context_module.atomic_write_target

        @contextmanager
        def fail_on_docx(target):
            if Path(target).suffix == ".docx":
                raise FileOperationError("Simulated docx commit failure")
            with real_atomic_write(target) as tmp_target:
                yield tmp_target

        monkeypatch.setattr(
            document_context_module, "atomic_write_target", fail_on_docx
        )

        res = await add_digital_signature(str(doc_file), "Alice")
        assert res["status"] == "error"
        assert res["error_type"] == "file_operation"
        assert not (tmp_path / "new_sig.protection").exists()

        reopened = Document(str(doc_file))
        assert [p.text for p in reopened.paragraphs] == ["Original clause"]

    @pytest.mark.asyncio
    async def test_signature_docx_save_failure_restores_previous_sidecar(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        doc_file = tmp_path / "existing_sig.docx"
        doc = Document()
        doc.add_paragraph("Original clause")
        doc.save(str(doc_file))

        metadata_file = tmp_path / "existing_sig.protection"
        previous_bytes = b'{"type": "restricted", "password_hash": "preserved"}'
        metadata_file.write_bytes(previous_bytes)

        real_atomic_write = document_context_module.atomic_write_target

        @contextmanager
        def fail_on_docx(target):
            if Path(target).suffix == ".docx":
                raise FileOperationError("Simulated docx commit failure")
            with real_atomic_write(target) as tmp_target:
                yield tmp_target

        monkeypatch.setattr(
            document_context_module, "atomic_write_target", fail_on_docx
        )

        res = await add_digital_signature(str(doc_file), "Alice")
        assert res["status"] == "error"
        assert res["error_type"] == "file_operation"
        assert metadata_file.read_bytes() == previous_bytes

    @pytest.mark.asyncio
    async def test_signature_suppresses_rollback_error_and_propagates_primary(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        doc_file = tmp_path / "rollback_err.docx"
        doc = Document()
        doc.add_paragraph("Original clause")
        doc.save(str(doc_file))

        real_atomic_write = document_context_module.atomic_write_target

        @contextmanager
        def fail_on_docx(target):
            if Path(target).suffix == ".docx":
                raise FileOperationError("Primary docx save error")
            with real_atomic_write(target) as tmp_target:
                yield tmp_target

        def fail_unlink(self, *args, **kwargs):
            raise OSError("Simulated rollback unlink error")

        monkeypatch.setattr(
            document_context_module, "atomic_write_target", fail_on_docx
        )
        monkeypatch.setattr(Path, "unlink", fail_unlink)

        res = await add_digital_signature(str(doc_file), "Alice")
        assert res["status"] == "error"
        assert res["error_type"] == "file_operation"
        assert "Primary docx save error" in res["message"]


class TestReadProtectionMetadataHardening:
    """Test O_NOFOLLOW, regular-file, and size-bound checks on sidecar reads."""

    def test_o_nofollow_rejects_symlink(self, tmp_path: Path):
        target = tmp_path / "real_meta.json"
        target.write_text('{"type": "restricted"}', encoding="utf-8")
        meta_link = tmp_path / "doc.protection"

        try:
            os.symlink(target, meta_link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlink creation requires elevated privileges on this host")

        with pytest.raises(SecurityError, match="must not be a symlink"):
            _read_protection_metadata(meta_link)

    def test_fallback_is_symlink_check_when_o_nofollow_absent(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        target = tmp_path / "real_meta.json"
        target.write_text('{"type": "restricted"}', encoding="utf-8")
        meta_link = tmp_path / "doc.protection"

        try:
            os.symlink(target, meta_link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlink creation requires elevated privileges on this host")

        monkeypatch.delattr(os, "O_NOFOLLOW", raising=False)
        with pytest.raises(SecurityError, match="must not be a symlink"):
            _read_protection_metadata(meta_link)

    def test_rejects_non_regular_file_and_oversized_sidecar(self, tmp_path: Path):
        dir_sidecar = tmp_path / "dir.protection"
        dir_sidecar.mkdir()
        with pytest.raises(DocumentProcessingError, match="regular file"):
            _read_protection_metadata(dir_sidecar)

        oversized = tmp_path / "oversized.protection"
        oversized.write_bytes(b"{" + b"a" * MAX_METADATA_BYTES + b"}")
        with pytest.raises(DocumentProcessingError, match="exceeds maximum"):
            _read_protection_metadata(oversized)
