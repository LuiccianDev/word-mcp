"""Tests for document protection and PBKDF2 password hashing."""

from unittest.mock import patch

import msoffcrypto
import pytest
from docx import Document

from word_mcp.core.protection import (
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
