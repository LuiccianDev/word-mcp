"""Tests for document protection and PBKDF2 password hashing."""

import hashlib
import os
import stat

import pytest
from docx import Document

from word_mcp.core.document_context import atomic_write_target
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
