"""Tests for document protection, encryption, metadata hardening, and verification."""

import json
import os
from pathlib import Path
from typing import Any

import msoffcrypto
import pytest
from docx import Document

from word_mcp.core import protection as protection_module
from word_mcp.core.protection import (
    MAX_METADATA_BYTES,
    _encrypt_docx_file,
    _read_protection_metadata,
    core_add_protection_info,
    core_is_section_editable,
    core_protect_document,
    core_unprotect_document,
    core_verify_document_protection,
    core_verify_signature,
    hash_password,
    verify_password,
)
from word_mcp.exception import (
    DocumentProcessingError,
    FileOperationError,
    SecurityError,
)
from word_mcp.exception.unprotect import remove_protection_info
from word_mcp.tools.protection_tools import (
    add_digital_signature,
    add_restricted_editing,
    protect_document,
    unprotect_document,
    verify_document,
)


def _create_sample_docx(path: Path, text: str = "Sample document content") -> Path:
    """Create a minimal valid .docx file at the given path."""
    doc = Document()
    doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _create_symlink_or_skip(target: Path, link_path: Path) -> None:
    """Create a symlink or skip the test if the host forbids symlink creation."""
    try:
        os.symlink(target, link_path)
    except (OSError, NotImplementedError):
        pytest.skip("Symlink creation requires elevated privileges on this host")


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


class TestProtectionToolValidations:
    """Test MCP protection tool input validations and optional parameters."""

    @pytest.mark.asyncio
    @pytest.mark.parametrize("bad_password", ["", "   "])
    async def test_protect_document_rejects_empty_password(
        self, tmp_path: Path, bad_password: str
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "empty_pw_protect.docx")

        res = await protect_document(filename=str(doc_file), password=bad_password)
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert res["recoverable"] is False
        assert "Password cannot be empty" in res["message"]

    @pytest.mark.asyncio
    @pytest.mark.parametrize("bad_password", ["", "   "])
    async def test_unprotect_document_rejects_empty_password(
        self, tmp_path: Path, bad_password: str
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "empty_pw_unprotect.docx")
        core_protect_document(str(doc_file), "ValidSecret123")

        res = await unprotect_document(filename=str(doc_file), password=bad_password)
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert res["recoverable"] is False
        assert "Password cannot be empty" in res["message"]

    @pytest.mark.asyncio
    @pytest.mark.parametrize("bad_password", ["", "   "])
    async def test_add_restricted_editing_rejects_empty_password(
        self, tmp_path: Path, bad_password: str
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "empty_pw_restricted.docx")

        res = await add_restricted_editing(
            filename=str(doc_file),
            password=bad_password,
            editable_sections=["Intro"],
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert res["recoverable"] is False
        assert "Password cannot be empty" in res["message"]

    @pytest.mark.asyncio
    async def test_add_restricted_editing_rejects_empty_sections(
        self, tmp_path: Path
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "empty_sections.docx")

        res = await add_restricted_editing(
            filename=str(doc_file),
            password="ValidPassword123",
            editable_sections=[],
        )
        assert res["status"] == "error"
        assert res["error_type"] == "validation"
        assert "No editable sections specified" in res["message"]

    @pytest.mark.asyncio
    async def test_add_digital_signature_without_reason_verifies_cleanly(
        self, tmp_path: Path
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "signed_no_reason.docx", "Body text")

        sign_res = await add_digital_signature(
            filename=str(doc_file), signer_name="Bob", reason=None
        )
        assert sign_res["status"] == "success"
        assert sign_res["success"] is True

        signed_doc = Document(str(doc_file))
        sig_text = signed_doc.paragraphs[-1].text
        assert "Digitally signed by: Bob" in sig_text
        assert "Reason:" not in sig_text
        assert "Signature ID:" in sig_text

        metadata = json.loads(
            (tmp_path / "signed_no_reason.protection").read_text(encoding="utf-8")
        )
        assert "reason" not in metadata["signature"]

        verify_res = await verify_document(filename=str(doc_file))
        assert verify_res["status"] == "success"
        assert verify_res["success"] is True
        assert "valid" in verify_res["message"].lower()


class TestEncryptionAndDecryption:
    """Test encryption, decryption, stale sidecar cleanup, and error translation."""

    def test_double_encryption_rejected(self, tmp_path: Path) -> None:
        doc_file = _create_sample_docx(tmp_path / "double_encrypt.docx")
        core_protect_document(str(doc_file), "FirstSecret1!")

        with pytest.raises(DocumentProcessingError, match="already encrypted"):
            core_protect_document(str(doc_file), "SecondSecret2!")

        with pytest.raises(DocumentProcessingError, match="already encrypted"):
            _encrypt_docx_file(
                str(doc_file), "SecondSecret2!", reject_if_encrypted=True
            )

    @pytest.mark.asyncio
    async def test_protect_document_tool_rejects_double_encryption(
        self, tmp_path: Path
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "double_encrypt_tool.docx")
        first = await protect_document(str(doc_file), "FirstSecret1!")
        assert first["status"] == "success"

        second = await protect_document(str(doc_file), "SecondSecret2!")
        assert second["status"] == "error"
        assert second["error_type"] == "document_processing"

    def test_unprotect_plain_document_rejected(self, tmp_path: Path) -> None:
        doc_file = _create_sample_docx(tmp_path / "plain_unprotect.docx")

        with pytest.raises(DocumentProcessingError, match="not encrypted"):
            core_unprotect_document(str(doc_file), "AnyPassword1!")

    @pytest.mark.asyncio
    async def test_unprotect_document_tool_rejects_plain_document(
        self, tmp_path: Path
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "plain_unprotect_tool.docx")

        res = await unprotect_document(str(doc_file), "AnyPassword1!")
        assert res["status"] == "error"
        assert res["error_type"] == "document_processing"
        assert "not encrypted" in res["message"]

    def test_core_protect_document_removes_stale_sidecar(self, tmp_path: Path) -> None:
        doc_file = _create_sample_docx(tmp_path / "stale_sidecar.docx")
        sidecar = tmp_path / "stale_sidecar.protection"
        sidecar.write_text(
            json.dumps({"type": "restricted", "password_hash": "old"}),
            encoding="utf-8",
        )
        assert sidecar.exists()

        res = core_protect_document(str(doc_file), "EncryptNow1!")
        assert res["status"] == "success"
        assert not sidecar.exists()

    def test_core_protect_document_sidecar_removal_oserror(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "stale_oserror.docx")
        sidecar = tmp_path / "stale_oserror.protection"
        sidecar.write_text(json.dumps({"type": "restricted"}), encoding="utf-8")

        def _failing_remove(path: Any) -> None:
            raise OSError("permission denied")

        monkeypatch.setattr(protection_module.os, "remove", _failing_remove)

        with pytest.raises(
            FileOperationError, match="Failed to remove stale protection metadata"
        ):
            core_protect_document(str(doc_file), "EncryptNow1!")

    def test_encrypt_docx_file_error_translation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        missing_file = tmp_path / "missing.docx"
        with pytest.raises(FileOperationError, match="Failed to encrypt document"):
            _encrypt_docx_file(str(missing_file), "Secret123")

        invalid_file = tmp_path / "not_a_docx.docx"
        invalid_file.write_bytes(b"not a valid zip or ole2 document")
        with pytest.raises(DocumentProcessingError, match="Failed to encrypt document"):
            _encrypt_docx_file(str(invalid_file), "Secret123")

        valid_file = _create_sample_docx(tmp_path / "runtime_err.docx")

        class _BoomOfficeFile:
            def __init__(self, _fh: Any) -> None:
                pass

            def is_encrypted(self) -> bool:
                return False

            def encrypt(self, password: str, outfile: Any) -> None:
                raise RuntimeError("unexpected cipher error")

        monkeypatch.setattr(msoffcrypto, "OfficeFile", _BoomOfficeFile)
        with pytest.raises(DocumentProcessingError, match="unexpected cipher error"):
            _encrypt_docx_file(str(valid_file), "Secret123")

    def test_unprotect_document_error_translation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        missing_file = tmp_path / "missing_unprotect.docx"
        with pytest.raises(FileOperationError, match="Failed to decrypt document"):
            core_unprotect_document(str(missing_file), "Secret123")

        invalid_file = tmp_path / "invalid_unprotect.docx"
        invalid_file.write_bytes(b"corrupted non-office payload")
        with pytest.raises(DocumentProcessingError, match="Failed to decrypt document"):
            core_unprotect_document(str(invalid_file), "Secret123")

        doc_file = _create_sample_docx(tmp_path / "decrypt_boom.docx")

        class _BoomDecryptOfficeFile:
            def __init__(self, _fh: Any) -> None:
                pass

            def is_encrypted(self) -> bool:
                return True

            def load_key(self, password: str) -> None:
                pass

            def decrypt(self, outfile: Any) -> None:
                raise RuntimeError("unexpected decrypt failure")

        monkeypatch.setattr(msoffcrypto, "OfficeFile", _BoomDecryptOfficeFile)
        with pytest.raises(DocumentProcessingError, match="unexpected decrypt failure"):
            core_unprotect_document(str(doc_file), "Secret123")

    def test_verify_document_protection_format_and_oserror_translation(
        self, tmp_path: Path
    ) -> None:
        invalid_file = tmp_path / "bad_format.docx"
        invalid_file.write_bytes(b"plain text, not a docx")
        with pytest.raises(DocumentProcessingError, match="not a valid Word document"):
            core_verify_document_protection(str(invalid_file))

        missing_file = tmp_path / "does_not_exist.docx"
        with pytest.raises(FileOperationError, match="Cannot read document"):
            core_verify_document_protection(str(missing_file))


class TestMetadataHardeningAndSignatures:
    """Test .protection metadata size/type hardening and invalid signature handling."""

    def test_read_protection_metadata_rejects_oversized_sidecar(
        self, tmp_path: Path
    ) -> None:
        sidecar = tmp_path / "oversized.protection"
        payload = '{"pad": "' + ("a" * (MAX_METADATA_BYTES + 16)) + '"}'
        sidecar.write_text(payload, encoding="utf-8")
        assert sidecar.stat().st_size > MAX_METADATA_BYTES

        with pytest.raises(
            DocumentProcessingError, match="exceeds maximum allowed size"
        ):
            _read_protection_metadata(sidecar)

    def test_read_protection_metadata_rejects_non_object_json(
        self, tmp_path: Path
    ) -> None:
        sidecar = tmp_path / "list_meta.protection"
        sidecar.write_text("[]", encoding="utf-8")

        with pytest.raises(DocumentProcessingError, match="must be a JSON object"):
            _read_protection_metadata(sidecar)

    def test_read_protection_metadata_rejects_symlink(self, tmp_path: Path) -> None:
        target = tmp_path / "real_meta.json"
        target.write_text('{"type": "restricted"}', encoding="utf-8")
        link = tmp_path / "link.protection"
        _create_symlink_or_skip(target, link)

        with pytest.raises(SecurityError, match="must not be a symlink"):
            _read_protection_metadata(link)

    def test_verify_document_protection_corrupt_oversized_and_symlink(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        doc_file = _create_sample_docx(tmp_path / "verify_meta_err.docx")
        sidecar = tmp_path / "verify_meta_err.protection"

        # Corrupt JSON
        sidecar.write_text("{not valid json", encoding="utf-8")
        ok, msg = core_verify_document_protection(str(doc_file))
        assert ok is False
        assert "Error verifying protection:" in msg

        # Non-object JSON
        sidecar.write_text("[]", encoding="utf-8")
        ok, msg = core_verify_document_protection(str(doc_file))
        assert ok is False
        assert "must be a JSON object" in msg

        # Oversized sidecar
        sidecar.write_text(
            '{"pad": "' + ("x" * (MAX_METADATA_BYTES + 16)) + '"}', encoding="utf-8"
        )
        ok, msg = core_verify_document_protection(str(doc_file))
        assert ok is False
        assert "exceeds maximum allowed size" in msg

        # SecurityError raised inside _read_protection_metadata must propagate
        def _raise_security(_path: Path) -> dict[str, Any]:
            raise SecurityError("symlink detected during read")

        monkeypatch.setattr(
            protection_module, "_read_protection_metadata", _raise_security
        )
        with pytest.raises(SecurityError, match="symlink detected during read"):
            core_verify_document_protection(str(doc_file))

    def test_verify_signature_invalid_states_and_symlink_propagation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        # Unsigned document (no sidecar)
        unsigned_doc = _create_sample_docx(tmp_path / "unsigned.docx")
        ok, msg = core_verify_signature(str(unsigned_doc))
        assert ok is False
        assert msg == "Document is not signed"

        # Non-signature protection type
        restricted_doc = _create_sample_docx(tmp_path / "not_signature.docx")
        (tmp_path / "not_signature.protection").write_text(
            json.dumps({"type": "restricted", "password_hash": ""}), encoding="utf-8"
        )
        ok, msg = core_verify_signature(str(restricted_doc))
        assert ok is False
        assert "restricted protection, not a signature" in msg

        # Missing content_hash in signature metadata
        missing_hash_doc = _create_sample_docx(tmp_path / "missing_hash.docx")
        (tmp_path / "missing_hash.protection").write_text(
            json.dumps({"type": "signature", "signature": {"signer": "Alice"}}),
            encoding="utf-8",
        )
        ok, msg = core_verify_signature(str(missing_hash_doc))
        assert ok is False
        assert msg == "Invalid signature: missing content hash"

        # Corrupt JSON in signature sidecar
        corrupt_doc = _create_sample_docx(tmp_path / "corrupt_sig.docx")
        (tmp_path / "corrupt_sig.protection").write_text(
            "{corrupt json", encoding="utf-8"
        )
        ok, msg = core_verify_signature(str(corrupt_doc))
        assert ok is False
        assert "Error verifying signature:" in msg

        # SecurityError raised during metadata read propagates
        def _raise_security(_path: Path) -> dict[str, Any]:
            raise SecurityError("symlink rejected in signature verification")

        monkeypatch.setattr(
            protection_module, "_read_protection_metadata", _raise_security
        )
        with pytest.raises(
            SecurityError, match="symlink rejected in signature verification"
        ):
            core_verify_signature(str(corrupt_doc))

    def test_verify_signature_rejects_symlinked_sidecar(self, tmp_path: Path) -> None:
        doc_file = _create_sample_docx(tmp_path / "sig_symlink.docx")
        target = tmp_path / "target_sig.json"
        target.write_text('{"type": "signature"}', encoding="utf-8")
        link = tmp_path / "sig_symlink.protection"
        _create_symlink_or_skip(target, link)

        with pytest.raises(SecurityError, match="must not be a symlink"):
            core_verify_signature(str(doc_file))


class TestProtectionUtilities:
    """Test public protection utility functions and true_encryption lifecycle."""

    def test_is_section_editable_all_modes(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        # No sidecar -> editable
        plain_doc = _create_sample_docx(tmp_path / "editable_plain.docx")
        assert core_is_section_editable(str(plain_doc), "Section 1") is True

        # Restricted -> allowed vs blocked
        restricted_doc = _create_sample_docx(tmp_path / "editable_restricted.docx")
        core_add_protection_info(
            str(restricted_doc),
            protection_type="restricted",
            password_hash=hash_password("Pass123!"),
            sections=["AllowedSection"],
        )
        assert core_is_section_editable(str(restricted_doc), "AllowedSection") is True
        assert core_is_section_editable(str(restricted_doc), "BlockedSection") is False

        # Password -> not editable
        password_doc = _create_sample_docx(tmp_path / "editable_password.docx")
        (tmp_path / "editable_password.protection").write_text(
            json.dumps({"type": "password", "password_hash": hash_password("Pw1!")}),
            encoding="utf-8",
        )
        assert core_is_section_editable(str(password_doc), "AnySection") is False

        # Signature -> editable (non-restricted, non-password)
        signed_doc = _create_sample_docx(tmp_path / "editable_signed.docx")
        (tmp_path / "editable_signed.protection").write_text(
            json.dumps({"type": "signature", "signature": {"signer": "Alice"}}),
            encoding="utf-8",
        )
        assert core_is_section_editable(str(signed_doc), "AnySection") is True

        # Corrupt sidecar -> returns False
        corrupt_doc = _create_sample_docx(tmp_path / "editable_corrupt.docx")
        (tmp_path / "editable_corrupt.protection").write_text(
            "{broken json", encoding="utf-8"
        )
        assert core_is_section_editable(str(corrupt_doc), "AnySection") is False

        # SecurityError raised inside _read_protection_metadata propagates
        def _raise_security(_path: Path) -> dict[str, Any]:
            raise SecurityError("symlink rejected in editable check")

        monkeypatch.setattr(
            protection_module, "_read_protection_metadata", _raise_security
        )
        with pytest.raises(SecurityError, match="symlink rejected in editable check"):
            core_is_section_editable(str(corrupt_doc), "AnySection")

    def test_is_section_editable_rejects_symlink_sidecar(self, tmp_path: Path) -> None:
        doc_file = _create_sample_docx(tmp_path / "editable_symlink.docx")
        target = tmp_path / "target_editable.json"
        target.write_text('{"type": "restricted"}', encoding="utf-8")
        link = tmp_path / "editable_symlink.protection"
        _create_symlink_or_skip(target, link)

        with pytest.raises(SecurityError, match="must not be a symlink"):
            core_is_section_editable(str(doc_file), "Section 1")

    def test_add_protection_info_true_encryption_and_remove_flow(
        self, tmp_path: Path
    ) -> None:
        doc_file = _create_sample_docx(
            tmp_path / "true_enc.docx", "Secret encrypted text"
        )
        pwd = "TrueEncryptionKey99!"
        hashed = hash_password(pwd)

        added = core_add_protection_info(
            str(doc_file),
            protection_type="password",
            password_hash=hashed,
            raw_password=pwd,
        )
        assert added is True

        sidecar = tmp_path / "true_enc.protection"
        metadata = json.loads(sidecar.read_text(encoding="utf-8"))
        assert metadata["true_encryption"] is True
        assert metadata["type"] == "password"

        with open(doc_file, "rb") as fh:
            assert msoffcrypto.OfficeFile(fh).is_encrypted() is True

        # Wrong password fails before decryption
        ok, msg = remove_protection_info(str(doc_file), password="WrongPassword")
        assert ok is False
        assert msg == "Incorrect password"
        assert sidecar.exists()

        # Correct password decrypts document and removes sidecar
        ok, msg = remove_protection_info(str(doc_file), password=pwd)
        assert ok is True
        assert msg == "Protection removed successfully"
        assert not sidecar.exists()

        with open(doc_file, "rb") as fh:
            assert msoffcrypto.OfficeFile(fh).is_encrypted() is False
        reopened = Document(str(doc_file))
        assert reopened.paragraphs[0].text == "Secret encrypted text"

    def test_remove_protection_info_error_and_edge_cases(self, tmp_path: Path) -> None:
        # Unprotected document (no sidecar)
        plain_doc = _create_sample_docx(tmp_path / "no_protection.docx")
        ok, msg = remove_protection_info(str(plain_doc), password="Any")
        assert ok is False
        assert msg == "Document is not protected"

        # Invalid / out-of-sandbox path
        outside_path = tmp_path.parent / "outside_sandbox.docx"
        ok, msg = remove_protection_info(str(outside_path), password="Any")
        assert ok is False
        assert "Error removing protection:" in msg

        # true_encryption with empty password_hash and missing password
        missing_pw_doc = _create_sample_docx(tmp_path / "true_enc_no_pw.docx")
        (tmp_path / "true_enc_no_pw.protection").write_text(
            json.dumps(
                {"type": "password", "password_hash": "", "true_encryption": True}
            ),
            encoding="utf-8",
        )
        ok, msg = remove_protection_info(str(missing_pw_doc), password=None)
        assert ok is False
        assert msg == "Incorrect password"

        # true_encryption where decryption fails (file is not actually encrypted)
        ok, msg = remove_protection_info(str(missing_pw_doc), password="SomePassword")
        assert ok is False
        assert "Failed to decrypt document:" in msg

        # Corrupt JSON in sidecar triggers generic error handler
        corrupt_doc = _create_sample_docx(tmp_path / "remove_corrupt.docx")
        (tmp_path / "remove_corrupt.protection").write_text(
            "{corrupt json", encoding="utf-8"
        )
        ok, msg = remove_protection_info(str(corrupt_doc), password="Any")
        assert ok is False
        assert "Error removing protection:" in msg
