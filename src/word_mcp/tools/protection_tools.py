"""Protection tools for Word Document Server.

These tools handle document protection features such as
password protection, restricted editing, and digital signatures.
"""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Annotated, Any

from pydantic import Field

from word_mcp.core import (
    core_add_protection_info,
    core_create_signature_info,
    core_protect_document,
    core_unprotect_document,
    core_verify_document_protection,
    hash_password,
)
from word_mcp.core.document_context import document_context
from word_mcp.core.protection import _resolve_metadata_path, _restore_docx_bytes
from word_mcp.exception import ValidationError
from word_mcp.models.input_models import (
    FilenameArg,
    OptionalPasswordArg,
    PasswordArg,
)
from word_mcp.models.response_models import ProtectionResult
from word_mcp.validation.document_validators import (
    validate_docx_write,
    validate_file_read,
    validate_file_write,
)


def _require_non_empty_password(password: str) -> None:
    if not password or not password.strip():
        raise ValidationError(
            "Password cannot be empty.",
            suggestion="Provide a non-empty password string.",
        )


@validate_docx_write("filename", check_ooxml=True)
def protect_document(
    filename: FilenameArg, password: PasswordArg
) -> dict[str, Any]:
    """Add password protection to a Word document."""
    _require_non_empty_password(password)
    result = core_protect_document(filename, password)

    return ProtectionResult(
        status="success",
        filename=filename,
        protection_type="password",
        success=True,
        message=result["message"],
    ).model_dump()


@validate_file_write("filename")
def unprotect_document(
    filename: FilenameArg, password: PasswordArg
) -> dict[str, Any]:
    """Remove password protection from a Word document."""
    _require_non_empty_password(password)
    result = core_unprotect_document(filename, password)

    return ProtectionResult(
        status="success",
        filename=filename,
        protection_type="password",
        success=True,
        message=result["message"],
    ).model_dump()


@validate_docx_write("filename", check_ooxml=True)
def add_restricted_editing(
    filename: FilenameArg,
    password: PasswordArg,
    editable_sections: Annotated[
        list[str],
        Field(
            min_length=1,
            description="Non-empty list of section names that remain editable under restriction.",
        ),
    ],
) -> dict[str, Any]:
    """Add restricted editing to a Word document."""
    _require_non_empty_password(password)
    if not editable_sections:
        raise ValidationError(
            "No editable sections specified.",
            suggestion="Provide a non-empty list of editable section names.",
        )

    password_hash = hash_password(password)
    core_add_protection_info(
        filename,
        protection_type="restricted",
        password_hash=password_hash,
        sections=editable_sections,
    )

    return ProtectionResult(
        status="success",
        filename=filename,
        protection_type="restricted",
        success=True,
        message=f"Restricted editing applied. Editable: {', '.join(editable_sections)}",
    ).model_dump()


@validate_docx_write("filename")
def add_digital_signature(
    filename: FilenameArg,
    signer_name: Annotated[
        str,
        Field(
            min_length=1,
            description="Full name of the signer recorded in the signature block.",
        ),
    ],
    reason: Annotated[
        str | None,
        Field(description="Optional reason for signing the document."),
    ] = None,
) -> dict[str, Any]:
    """Add a digital signature to a Word document."""
    _resolve_metadata_path(filename)
    original_bytes = Path(filename).read_bytes()
    with document_context(filename, mode="write") as doc:
        signature_info = core_create_signature_info(doc, signer_name, reason)

        doc.add_paragraph("")
        sig_para = doc.add_paragraph()
        sig_para.add_run(f"Digitally signed by: {signer_name}").bold = True
        if reason:
            sig_para.add_run(f"\nReason: {reason}")
        sig_para.add_run(
            f"\nDate: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )
        sig_para.add_run(f"\nSignature ID: {signature_info['content_hash'][:8]}")

    try:
        core_add_protection_info(
            filename,
            protection_type="signature",
            password_hash="",
            signature_info=signature_info,
        )
    except BaseException:
        _restore_docx_bytes(filename, original_bytes)
        raise

    return ProtectionResult(
        status="success",
        filename=filename,
        protection_type="signature",
        success=True,
        message="Digital signature added",
    ).model_dump()


@validate_file_read("filename")
def verify_document(
    filename: FilenameArg, password: OptionalPasswordArg = None
) -> dict[str, Any]:
    """Verify document protection and/or digital signature."""
    is_verified, message = core_verify_document_protection(filename, password)

    return ProtectionResult(
        status="success",
        filename=filename,
        protection_type="verification",
        success=is_verified,
        message=message,
    ).model_dump()
