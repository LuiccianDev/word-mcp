"""Document context management for Word Document Server.

This module provides atomic file persistence and a single-open context manager
for handling Word documents, ensuring crash-safe saves and consistent error mapping.
"""

from __future__ import annotations

import contextlib
import os
import shutil
import stat
import tempfile
from collections.abc import Generator, Iterator
from contextlib import contextmanager
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentType
from docx.opc.exceptions import PackageNotFoundError

from word_mcp.exception import (
    DocumentProcessingError,
    FileOperationError,
    ValidationError,
)
from word_mcp.utils.path_redaction import redact_path, sanitize_text


@contextmanager
def atomic_write_target(target: str | Path, mode: int | None = None) -> Iterator[Path]:
    """Stage writes to a same-directory temp file and replace atomically via os.replace.

    Creating the temp file in ``target_path.parent`` guarantees the rename stays on
    the same filesystem, and closing the OS descriptor before yielding avoids
    Windows file-locking errors during ``doc.save()`` or ``os.replace()``.

    When ``mode`` is provided, ``os.chmod(tmp_path, mode)`` is applied before
    ``os.replace`` instead of copying the existing target file's permissions.
    """
    target_path = Path(target)
    parent = target_path.parent
    try:
        parent.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise FileOperationError(
            f"Cannot create parent directory '{redact_path(parent)}': {sanitize_text(str(exc))}",
            suggestion=(
                "Verify write permissions, ensure no ancestor path is an existing file, "
                "and confirm the target directory is within WORD_MCP_DIRS."
            ),
        ) from exc

    fd, tmp_name = tempfile.mkstemp(
        dir=str(parent),
        prefix=f".{target_path.stem}.",
        suffix=target_path.suffix or ".tmp",
    )
    tmp_path = Path(tmp_name)
    fd_closed = False
    try:
        os.close(fd)
        fd_closed = True
        yield tmp_path
        if mode is not None:
            with contextlib.suppress(OSError):
                os.chmod(tmp_path, mode)
        elif target_path.exists():
            with contextlib.suppress(OSError):
                shutil.copymode(target_path, tmp_path)
        try:
            os.replace(tmp_path, target_path)
        except PermissionError as exc:
            raise FileOperationError(
                f"Cannot replace target file '{redact_path(target_path)}': {sanitize_text(str(exc))}",
                suggestion="Close the document in Microsoft Word and verify write permissions.",
            ) from exc
    except BaseException:
        if not fd_closed:
            with contextlib.suppress(OSError):
                os.close(fd)
        with contextlib.suppress(OSError):
            os.chmod(tmp_path, stat.S_IRUSR | stat.S_IWUSR)
        with contextlib.suppress(OSError):
            tmp_path.unlink(missing_ok=True)
        raise


@contextmanager
def document_context(
    filename: str | Path, mode: str = "read"
) -> Generator[DocumentType, None, None]:
    """Single-open Document lifecycle manager with atomic write on mode='write'/'create'."""
    target = os.fspath(filename)
    if mode not in ("read", "write", "create"):
        raise ValidationError(f"Unsupported document_context mode: '{mode}'.")
    if not os.path.exists(target) and mode == "read":
        raise DocumentProcessingError(f"Document not found: {redact_path(target)}")

    try:
        if mode == "create":
            doc = Document()
        elif os.path.exists(target):
            from word_mcp.validation.document_validators import _fast_check_ooxml_zip

            with open(target, "rb") as fh:
                _fast_check_ooxml_zip(fh, display_path=target)
                fh.seek(0)
                doc = Document(fh)
        else:
            doc = Document()

        yield doc

        if mode in ("write", "create"):
            with atomic_write_target(target) as tmp_path:
                doc.save(str(tmp_path))

    except PackageNotFoundError as exc:
        raise DocumentProcessingError(
            f"Invalid Word document: {redact_path(target)}"
        ) from exc
    except (
        DocumentProcessingError,
        FileNotFoundError,
        PermissionError,
        FileOperationError,
    ):
        raise
    except OSError as error:
        raise FileOperationError(
            f"File system error: {sanitize_text(str(error))}"
        ) from error
