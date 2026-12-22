"""Tests for document protection and PBKDF2 password hashing."""

import hashlib
import os
import stat
from unittest.mock import patch

import msoffcrypto
import pytest
from docx import Document

from word_mcp.core.document_context import atomic_write_target
from word_mcp.core.protection import (
    _compute_document_content_hash,
    core_add_protection_info,
    core_protect_document,
    core_unprotect_document,
    core_verify_document_protection,
    hash_password,
    verify_password,
)
from word_mcp.exception import DocumentProcessingError, ValidationError
from word_mcp.exception.unprotect import remove_protection_info
from word_mcp.tools.protection_tools import add_restricted_editing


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

    def test_hash_password_uses_600000_iterations(self):
        hashed = hash_password("OwaspStrongPassword#2026")
        assert hashed.startswith("pbkdf2_sha256$600000$")

    def test_verify_password_accepts_legacy_100000_iteration_hash(self):
        pwd = "LegacyPassword123!"
        salt = "0123456789abcdef0123456789abcdef"
        dk = hashlib.pbkdf2_hmac(
            "sha256",
            pwd.encode("utf-8"),
            salt.encode("utf-8"),
            100_000,
        )
        legacy_hash = f"pbkdf2_sha256$100000${salt}${dk.hex()}"

        assert verify_password(pwd, legacy_hash) is True
        assert verify_password("WrongPassword", legacy_hash) is False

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

    @pytest.mark.skipif(
        os.name == "nt",
        reason="POSIX file mode bits are not enforced on Windows",
    )
    def test_protection_metadata_enforces_0600_on_overwrite(self, tmp_path):
        doc_file = tmp_path / "secure_doc.docx"
        doc = Document()
        doc.add_paragraph("Sensitive content")
        doc.save(str(doc_file))

        metadata_file = tmp_path / "secure_doc.protection"
        metadata_file.write_text('{"type": "restricted"}', encoding="utf-8")
        os.chmod(metadata_file, 0o644)
        assert stat.S_IMODE(metadata_file.stat().st_mode) == 0o644

        hashed = hash_password("SecretPass!2026")
        core_add_protection_info(
            str(doc_file),
            protection_type="restricted",
            password_hash=hashed,
            sections=["Intro"],
        )

        assert stat.S_IMODE(metadata_file.stat().st_mode) == 0o600

    @pytest.mark.skipif(
        os.name == "nt",
        reason="POSIX file mode bits are not enforced on Windows",
    )
    def test_atomic_write_target_preserves_mode_when_mode_is_none(self, tmp_path):
        target_file = tmp_path / "regular_file.txt"
        target_file.write_text("initial", encoding="utf-8")
        os.chmod(target_file, 0o644)
        assert stat.S_IMODE(target_file.stat().st_mode) == 0o644

        with atomic_write_target(target_file) as tmp_target:
            tmp_target.write_text("updated", encoding="utf-8")

        assert target_file.read_text(encoding="utf-8") == "updated"
        assert stat.S_IMODE(target_file.stat().st_mode) == 0o644




class TestSidecarRollback:
    """Test .docx rollback when paired .protection sidecar mutations fail."""

    def test_core_add_protection_info_rolls_back_docx_on_sidecar_write_failure(
        self, tmp_path, monkeypatch
    ):
        from contextlib import contextmanager
        from pathlib import Path

        from word_mcp.core import protection as prot_mod
        from word_mcp.core.document_context import (
            atomic_write_target as real_atomic_write_target,
        )

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "enc_rollback.docx"
        doc = Document()
        doc.add_paragraph("Plaintext body")
        doc.save(str(doc_file))
        original_bytes = doc_file.read_bytes()
        metadata_file = tmp_path / "enc_rollback.protection"

        @contextmanager
        def fail_on_sidecar(target, *args, **kwargs):
            if Path(target) == metadata_file:
                raise OSError("disk full writing sidecar")
            with real_atomic_write_target(target, *args, **kwargs) as tmp_target:
                yield tmp_target

        monkeypatch.setattr(prot_mod, "atomic_write_target", fail_on_sidecar)

        with pytest.raises(OSError, match="disk full writing sidecar"):
            core_add_protection_info(
                str(doc_file),
                protection_type="password",
                password_hash=hash_password("Secret1!"),
                raw_password="Secret1!",
            )

        assert doc_file.read_bytes() == original_bytes
        assert not metadata_file.exists()
        is_protected, msg = core_verify_document_protection(str(doc_file))
        assert is_protected is False
        assert msg == "Document is not protected"

    def test_core_protect_document_rolls_back_docx_on_stale_sidecar_remove_failure(
        self, tmp_path, monkeypatch
    ):
        from word_mcp.core import protection as prot_mod
        from word_mcp.core.protection import core_protect_document
        from word_mcp.exception import FileOperationError

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "protect_rollback.docx"
        doc = Document()
        doc.add_paragraph("Plaintext body")
        doc.save(str(doc_file))
        original_bytes = doc_file.read_bytes()

        metadata_file = tmp_path / "protect_rollback.protection"
        metadata_file.write_text('{"type": "restricted"}', encoding="utf-8")

        def fail_remove(path):
            raise PermissionError("sidecar locked")

        monkeypatch.setattr(prot_mod.os, "remove", fail_remove)

        with pytest.raises(
            FileOperationError, match="Failed to remove stale protection metadata"
        ):
            core_protect_document(str(doc_file), "Secret1!")

        assert doc_file.read_bytes() == original_bytes
        assert metadata_file.exists()

    def test_remove_protection_info_rolls_back_docx_on_sidecar_unlink_failure(
        self, tmp_path, monkeypatch
    ):
        from word_mcp.core import protection as prot_mod

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "unprotect_rollback.docx"
        doc = Document()
        doc.add_paragraph("Encrypted body")
        doc.save(str(doc_file))

        pwd = "SecretPassword1!"
        core_add_protection_info(
            str(doc_file),
            protection_type="password",
            password_hash=hash_password(pwd),
            raw_password=pwd,
        )
        encrypted_bytes = doc_file.read_bytes()
        metadata_file = tmp_path / "unprotect_rollback.protection"
        assert metadata_file.exists()

        def fail_remove(path):
            raise PermissionError("cannot unlink sidecar")

        monkeypatch.setattr(prot_mod.os, "remove", fail_remove)

        ok, msg = remove_protection_info(str(doc_file), password=pwd)
        assert ok is False
        assert "Error removing protection:" in msg
        assert doc_file.read_bytes() == encrypted_bytes
        assert metadata_file.exists()

        is_verified, _ = core_verify_document_protection(str(doc_file), password=pwd)
        assert is_verified is True

    @pytest.mark.asyncio
    async def test_add_digital_signature_rolls_back_docx_on_sidecar_write_failure(
        self, tmp_path, monkeypatch
    ):
        from word_mcp.exception import FileOperationError
        from word_mcp.tools import protection_tools

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "sig_rollback.docx"
        doc = Document()
        doc.add_paragraph("Contract clause 1")
        doc.save(str(doc_file))
        original_bytes = doc_file.read_bytes()

        def fail_sidecar(*args, **kwargs):
            raise FileOperationError("sidecar write denied")

        monkeypatch.setattr(protection_tools, "core_add_protection_info", fail_sidecar)

        res = await protection_tools.add_digital_signature(
            str(doc_file), "Alice", reason="Approval"
        )
        assert res["status"] == "error"
        assert res["error_type"] == "file_operation"
        assert doc_file.read_bytes() == original_bytes
        assert [p.text for p in Document(str(doc_file)).paragraphs] == [
            "Contract clause 1"
        ]
        assert not (tmp_path / "sig_rollback.protection").exists()

    def test_rollback_secondary_oserror_is_logged_and_preserves_primary_exception(
        self, tmp_path, monkeypatch, caplog
    ):
        import logging
        from contextlib import contextmanager

        from word_mcp.core import protection as prot_mod
        from word_mcp.core.document_context import (
            atomic_write_target as real_atomic_write_target,
        )
        from word_mcp.core.protection import core_protect_document
        from word_mcp.exception import FileOperationError

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "double_fail.docx"
        Document().save(str(doc_file))
        metadata_file = tmp_path / "double_fail.protection"
        metadata_file.write_text('{"type": "restricted"}', encoding="utf-8")

        write_calls = 0

        @contextmanager
        def fail_on_rollback(target):
            nonlocal write_calls
            write_calls += 1
            if write_calls == 2:
                raise OSError("rollback disk full")
            with real_atomic_write_target(target) as tmp_target:
                yield tmp_target

        def fail_remove(path):
            raise PermissionError("primary unlink failure")

        monkeypatch.setattr(prot_mod, "atomic_write_target", fail_on_rollback)
        monkeypatch.setattr(prot_mod.os, "remove", fail_remove)

        with caplog.at_level(logging.ERROR, logger="word_mcp.core.protection"):
            with pytest.raises(FileOperationError, match="primary unlink failure"):
                core_protect_document(str(doc_file), "Secret1!")

        assert any(
            "Failed to roll back document" in record.message
            and "rollback disk full" in record.message
            for record in caplog.records
        )


class TestPasswordEncryptionProtection:
    """Test OOXML password encryption, header-only verification, and direct-to-disk I/O."""

    @staticmethod
    def _create_sample_docx(path, text: str = "Confidential paragraph") -> None:
        doc = Document()
        doc.add_paragraph(text)
        doc.save(str(path))

    def test_protect_verify_unprotect_full_lifecycle(self, tmp_path):
        doc_file = tmp_path / "protected.docx"
        self._create_sample_docx(doc_file, "Top secret content")
        password = "StrongPassword#2026"

        # Encrypt document
        protect_result = core_protect_document(str(doc_file), password)
        assert protect_result == {
            "status": "success",
            "message": "Document encrypted successfully.",
        }
        assert list(tmp_path.iterdir()) == [doc_file]

        # Verify without password reports encrypted status
        is_protected, msg = core_verify_document_protection(str(doc_file))
        assert is_protected is True
        assert msg == "Document is protected with password protection"

        # Verify with valid password
        is_valid, msg = core_verify_document_protection(
            str(doc_file), password=password
        )
        assert is_valid is True
        assert msg == "Document is password-encrypted and password verified"

        # Verify with invalid password
        is_valid, msg = core_verify_document_protection(
            str(doc_file), password="WrongPassword"
        )
        assert is_valid is False
        assert msg == "Incorrect password"

        # Verify with empty password
        is_valid, msg = core_verify_document_protection(str(doc_file), password="")
        assert is_valid is False
        assert msg == "Incorrect password"

        # Unprotect with valid password
        unprotect_result = core_unprotect_document(str(doc_file), password)
        assert unprotect_result == {
            "status": "success",
            "message": "Document decrypted successfully.",
        }
        assert list(tmp_path.iterdir()) == [doc_file]

        # Verify decrypted document is readable and no longer protected
        is_protected, msg = core_verify_document_protection(str(doc_file))
        assert is_protected is False
        assert msg == "Document is not protected"

        restored = Document(str(doc_file))
        assert [p.text for p in restored.paragraphs] == ["Top secret content"]

    def test_verify_does_not_invoke_decrypt(self, tmp_path):
        doc_file = tmp_path / "verify_no_decrypt.docx"
        self._create_sample_docx(doc_file)
        password = "HeaderOnlyPassword1!"
        core_protect_document(str(doc_file), password)

        with patch.object(
            msoffcrypto.format.ooxml.OOXMLFile,
            "decrypt",
            side_effect=AssertionError(
                "decrypt must not be called during verification"
            ),
        ) as mock_decrypt:
            is_valid, msg = core_verify_document_protection(
                str(doc_file), password=password
            )
            assert is_valid is True
            assert msg == "Document is password-encrypted and password verified"

            is_valid, msg = core_verify_document_protection(
                str(doc_file), password="InvalidPassword"
            )
            assert is_valid is False
            assert msg == "Incorrect password"

            mock_decrypt.assert_not_called()

    def test_unprotect_wrong_password_preserves_file_and_cleans_temp_files(
        self, tmp_path
    ):
        doc_file = tmp_path / "intact.docx"
        self._create_sample_docx(doc_file, "Do not corrupt me")
        password = "CorrectPassword123!"
        core_protect_document(str(doc_file), password)
        encrypted_bytes = doc_file.read_bytes()

        with patch.object(
            msoffcrypto.format.ooxml.OOXMLFile,
            "decrypt",
            side_effect=AssertionError(
                "decrypt must not be called when verify_password=True rejects key"
            ),
        ) as mock_decrypt:
            with pytest.raises(ValidationError, match="Incorrect password"):
                core_unprotect_document(str(doc_file), "WrongPassword!")
            mock_decrypt.assert_not_called()

        # Encrypted file must remain byte-for-byte intact and no temp files left behind
        assert doc_file.read_bytes() == encrypted_bytes
        assert list(tmp_path.iterdir()) == [doc_file]

        # Document can still be decrypted afterwards with the real password
        core_unprotect_document(str(doc_file), password)
        assert [p.text for p in Document(str(doc_file)).paragraphs] == [
            "Do not corrupt me"
        ]

    def test_error_paths_clean_up_temp_files_and_preserve_original(self, tmp_path):
        doc_file = tmp_path / "plain.docx"
        self._create_sample_docx(doc_file, "Plain text")
        plain_bytes = doc_file.read_bytes()

        # Unprotecting an unencrypted document fails cleanly without temp file leaks
        with pytest.raises(DocumentProcessingError, match="Document is not encrypted"):
            core_unprotect_document(str(doc_file), "AnyPassword")
        assert doc_file.read_bytes() == plain_bytes
        assert list(tmp_path.iterdir()) == [doc_file]

        # Re-encrypting an already encrypted document fails cleanly without temp file leaks
        core_protect_document(str(doc_file), "FirstPassword")
        encrypted_bytes = doc_file.read_bytes()
        with pytest.raises(
            DocumentProcessingError, match="Document is already encrypted"
        ):
            core_protect_document(str(doc_file), "SecondPassword")
        assert doc_file.read_bytes() == encrypted_bytes
        assert list(tmp_path.iterdir()) == [doc_file]


class TestContentHashMergedCells:
    """Test _compute_document_content_hash deduplication on merged table cells."""

    def test_content_hash_deduplicates_merged_cells(self) -> None:
        doc = Document()
        doc.add_paragraph("Body")

        t_horiz = doc.add_table(rows=1, cols=5)
        t_horiz.cell(0, 0).merge(t_horiz.cell(0, 4)).text = "SPAN_HEADER"

        t_mixed = doc.add_table(rows=3, cols=3)
        t_mixed.cell(0, 0).merge(t_mixed.cell(2, 0)).text = "VERT_SPAN"
        t_mixed.cell(0, 1).merge(t_mixed.cell(1, 2)).text = "RECT_SPAN"
        t_mixed.cell(2, 1).text = "C21"
        t_mixed.cell(2, 2).text = "C22"

        expected_parts = [
            "Body",
            "SPAN_HEADER",
            "VERT_SPAN",
            "RECT_SPAN",
            "C21",
            "C22",
            "",
            "",
        ]
        expected_hash = hashlib.sha256(
            "\n".join(expected_parts).encode("utf-8")
        ).hexdigest()
        assert _compute_document_content_hash(doc) == expected_hash

    def test_content_hash_unchanged_for_unmerged_table(self) -> None:
        doc = Document()
        doc.add_paragraph("Intro")
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "A"
        table.cell(0, 1).text = "B"
        table.cell(1, 0).text = "C"
        table.cell(1, 1).text = "D"

        expected_parts = ["Intro", "A", "B", "C", "D", "", ""]
        expected_hash = hashlib.sha256(
            "\n".join(expected_parts).encode("utf-8")
        ).hexdigest()
        assert _compute_document_content_hash(doc) == expected_hash
