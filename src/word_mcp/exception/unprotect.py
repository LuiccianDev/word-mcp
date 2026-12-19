"""Deprecated compatibility re-export for removing document protection."""

from __future__ import annotations

import logging
import warnings


logger = logging.getLogger(__name__)


def remove_protection_info(
    filename: str, password: str | None = None
) -> tuple[bool, str]:
    """Remove protection metadata and decrypt the document if encrypted.

    .. deprecated::
        Import ``remove_protection_info`` from ``word_mcp.core.protection`` instead.
    """
    msg = (
        "'word_mcp.exception.unprotect.remove_protection_info' is deprecated; "
        "import from 'word_mcp.core.protection' instead."
    )
    warnings.warn(msg, DeprecationWarning, stacklevel=2)
    logger.warning("%s", msg)

    from word_mcp.core.protection import remove_protection_info as _remove

    return _remove(filename, password)
