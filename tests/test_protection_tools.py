"""Tests for document protection and PBKDF2 password hashing."""

import hashlib

import pytest
from docx import Document

from word_mcp.core.protection import (
    _compute_document_content_hash,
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
