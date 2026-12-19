"""Tests for document protection and PBKDF2 password hashing."""

import pytest
from docx import Document

from word_mcp.core.protection import (
    core_add_protection_info,
    core_verify_document_protection,
    hash_password,
    verify_password,
)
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


class TestProtectionErrorSanitization:
    """Verify protection handlers sanitize OSError, JSONDecodeError, and msoffcrypto errors."""

    def test_verify_and_remove_sanitize_malformed_json(
        self, tmp_path, monkeypatch: pytest.MonkeyPatch
    ):
        from word_mcp.core.protection import core_verify_signature

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "broken_meta.docx"
        Document().save(str(doc_file))
        meta_file = tmp_path / "broken_meta.protection"
        meta_file.write_text("{not valid json", encoding="utf-8")

        ok, msg = core_verify_document_protection(str(doc_file))
        assert ok is False
        assert "malformed" in msg.lower()
        assert "Expecting property name" not in msg
        assert str(tmp_path) not in msg

        sig_ok, sig_msg = core_verify_signature(str(doc_file))
        assert sig_ok is False
        assert "malformed" in sig_msg.lower()
        assert "Expecting property name" not in sig_msg
        assert str(tmp_path) not in sig_msg

        rm_ok, rm_msg = remove_protection_info(str(doc_file))
        assert rm_ok is False
        assert "malformed" in rm_msg.lower()
        assert "Expecting property name" not in rm_msg
        assert str(tmp_path) not in rm_msg

    def test_verify_document_sanitizes_file_format_and_oserror(
        self, tmp_path, monkeypatch: pytest.MonkeyPatch
    ):
        from unittest.mock import patch

        from word_mcp.exception import DocumentProcessingError, FileOperationError

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        bad_doc = tmp_path / "not_a_docx.docx"
        bad_doc.write_bytes(b"plain text not a zip or ole file")

        with pytest.raises(DocumentProcessingError) as exc_info:
            core_verify_document_protection(str(bad_doc))
        assert str(bad_doc) not in str(exc_info.value)
        assert "not a valid Word document" in str(exc_info.value)

        with patch("builtins.open", side_effect=OSError("secret disk path /dev/sda1")):
            with pytest.raises(FileOperationError) as os_exc_info:
                core_verify_document_protection(str(bad_doc))
        assert "secret disk path" not in str(os_exc_info.value)
        assert str(bad_doc) not in str(os_exc_info.value)

    def test_encrypt_decrypt_and_remove_sanitize_oserror_and_internal_errors(
        self, tmp_path, monkeypatch: pytest.MonkeyPatch
    ):
        from unittest.mock import patch

        from word_mcp.core.protection import (
            core_protect_document,
            core_unprotect_document,
            core_verify_signature,
        )
        from word_mcp.exception import DocumentProcessingError, FileOperationError

        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        doc_file = tmp_path / "sample.docx"
        Document().save(str(doc_file))

        with patch("builtins.open", side_effect=OSError("raw errno 13 /var/secret")):
            with pytest.raises(FileOperationError) as enc_os_exc:
                core_protect_document(str(doc_file), "Secret123!")
            assert "raw errno 13" not in str(enc_os_exc.value)
            assert "/var/secret" not in str(enc_os_exc.value)

            with pytest.raises(FileOperationError) as dec_os_exc:
                core_unprotect_document(str(doc_file), "Secret123!")
            assert "raw errno 13" not in str(dec_os_exc.value)
            assert "/var/secret" not in str(dec_os_exc.value)

        with patch(
            "msoffcrypto.OfficeFile",
            side_effect=RuntimeError("msoffcrypto internal secret"),
        ):
            with pytest.raises(DocumentProcessingError) as enc_exc:
                core_protect_document(str(doc_file), "Secret123!")
            assert "msoffcrypto internal secret" not in str(enc_exc.value)

            with pytest.raises(DocumentProcessingError) as dec_exc:
                core_unprotect_document(str(doc_file), "Secret123!")
            assert "msoffcrypto internal secret" not in str(dec_exc.value)

        meta_file = tmp_path / "sample.protection"
        meta_file.write_text('{"type": "signature"}', encoding="utf-8")
        with patch(
            "word_mcp.core.protection._read_protection_metadata",
            side_effect=OSError("raw io failure /etc/shadow"),
        ):
            ok, msg = core_verify_document_protection(str(doc_file))
            assert ok is False
            assert "raw io failure" not in msg
            assert "/etc/shadow" not in msg

            sig_ok, sig_msg = core_verify_signature(str(doc_file))
            assert sig_ok is False
            assert "raw io failure" not in sig_msg
            assert "/etc/shadow" not in sig_msg

            rm_ok, rm_msg = remove_protection_info(str(doc_file))
            assert rm_ok is False
            assert "raw io failure" not in rm_msg
            assert "/etc/shadow" not in rm_msg
