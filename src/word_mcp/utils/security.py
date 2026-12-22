"""Security utilities for file path validation.

This module provides functions for validating file paths against
allowed directories for security purposes.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

from word_mcp.config import resolve_allowed_directories as _resolve_allowed_directories
from word_mcp.exception.exception_core import SecurityError, ValidationError
from word_mcp.utils.path_redaction import redact_path, sanitize_text


_WIN_RESERVED_STEMS: frozenset[str] = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)


def _unc_share_root(normalized_unc: str) -> tuple[str, str] | None:
    """Return lowercase (server, share) for a slash-normalized //server/share path."""
    parts = [p for p in normalized_unc.lstrip("/").split("/") if p]
    if len(parts) >= 2:
        return parts[0].lower(), parts[1].lower()
    return None


def _is_case_insensitive_platform() -> bool:
    """Return True on platforms with case-insensitive default filesystems."""
    return os.name == "nt" or sys.platform == "darwin"


def _is_within_allowed_dir(resolved: Path, allowed_path: Path) -> bool:
    """Return True if resolved is equal to or inside allowed_path."""
    if resolved == allowed_path or resolved.is_relative_to(allowed_path):
        return True
    if _is_case_insensitive_platform():
        resolved_parts = tuple(part.casefold() for part in resolved.parts)
        allowed_parts = tuple(part.casefold() for part in allowed_path.parts)
        return (
            len(resolved_parts) >= len(allowed_parts)
            and resolved_parts[: len(allowed_parts)] == allowed_parts
        )
    return False


def _reject_unsafe_raw_path(raw: str, allowed_dirs: list[str], param_name: str) -> None:
    """Reject Win32 device prefixes, unauthorized UNC paths, and DOS device names."""
    normalized = raw.replace("\\", "/")
    safe_label = redact_path(raw, allowed_dirs=allowed_dirs)
    if normalized.startswith(("//./", "//?/")):
        raise SecurityError(
            f"Win32 device or extended namespace path '{safe_label}' is not permitted.",
            suggestion="Provide a standard path inside WORD_MCP_DIRS.",
            details={"param": param_name, "path": safe_label},
        )
    is_unc_syntax = normalized.startswith("//") and (
        os.name == "nt" or raw.startswith(("\\\\", "\\/", "/\\"))
    )
    if is_unc_syntax:
        target_share = _unc_share_root(normalized)
        allowed_shares = {
            share
            for d in allowed_dirs
            if d.replace("\\", "/").startswith("//")
            and (share := _unc_share_root(d.replace("\\", "/"))) is not None
        }
        if target_share is None or target_share not in allowed_shares:
            raise SecurityError(
                f"UNC network path '{safe_label}' is outside configured WORD_MCP_DIRS.",
                suggestion=(
                    "Move the target into an allowed local directory in WORD_MCP_DIRS."
                ),
                details={"param": param_name, "path": safe_label},
            )

    check_target = normalized
    if os.name != "nt" and not is_unc_syntax and check_target.startswith("//"):
        check_target = "/" + check_target.lstrip("/")
    for allowed_dir in allowed_dirs:
        norm_allowed = allowed_dir.replace("\\", "/").rstrip("/")
        if norm_allowed and check_target.lower().startswith(f"{norm_allowed.lower()}/"):
            check_target = check_target[len(norm_allowed) + 1 :]
            break

    for seg in check_target.split("/"):
        if not seg:
            continue
        stem = seg.rstrip(":").split(".", 1)[0].strip().upper()
        if stem in _WIN_RESERVED_STEMS:
            raise ValidationError(
                f"Parameter '{param_name}' contains reserved device name '{seg}'.",
                suggestion=(
                    "Use a normal filename that does not match a reserved Windows device name."
                ),
                details={"param": param_name, "path": safe_label},
            )


def get_allowed_directories() -> list[str]:
    """Get the list of allowed directories from environment variables.

    Reads ``WORD_MCP_DIRS`` (falling back to legacy ``MCP_ALLOWED_DIRECTORIES``),
    expanding leading ``~`` segments before resolving to absolute paths.

    Returns:
        List of absolute paths to directories where documents can be created/accessed.
        Defaults to ``['./documents']`` if neither variable is set.
    """
    allowed_dirs, _ = _resolve_allowed_directories()
    return allowed_dirs


def resolve_sandboxed_path(
    raw_path: str | Path,
    *,
    param_name: str = "filename",
) -> Path:
    """Validate path syntax and enforce WORD_MCP_DIRS containment.

    Expands leading ``~`` segments to the user's home directory and anchors
    relative paths to the first directory in ``WORD_MCP_DIRS`` before resolving
    and checking containment against all allowed directories.

    Raises:
        ValidationError: If the path is empty, whitespace-only, contains NUL, or is invalid.
        SecurityError: If the resolved path falls outside WORD_MCP_DIRS.
    """
    raw = os.fspath(raw_path)
    if not raw.strip():
        raise ValidationError(
            f"Parameter '{param_name}' must be a non-empty valid path.",
            suggestion=f"Provide a non-empty file path for '{param_name}'.",
            details={"param": param_name},
        )
    if "\x00" in raw:
        raise ValidationError(
            f"Parameter '{param_name}' contains an invalid NUL byte.",
            suggestion="Remove control characters from the file path.",
            details={"param": param_name},
        )

    allowed_dirs = get_allowed_directories()
    safe_label = redact_path(raw, allowed_dirs=allowed_dirs)
    if not allowed_dirs:
        raise SecurityError(
            "No allowed directories are configured in WORD_MCP_DIRS.",
            suggestion="Configure WORD_MCP_DIRS with one or more allowed directories.",
            details={"param": param_name, "path": safe_label},
        )

    _reject_unsafe_raw_path(raw, allowed_dirs, param_name)

    try:
        candidate = Path(raw).expanduser()
        if not candidate.is_absolute():
            candidate = Path(allowed_dirs[0]) / candidate
        resolved = candidate.resolve()
    except (OSError, RuntimeError, ValueError) as exc:
        raise ValidationError(
            f"Invalid path for '{param_name}': {sanitize_text(str(exc), allowed_dirs=allowed_dirs)}",
            suggestion=f"Provide a valid path for '{param_name}'.",
            details={"param": param_name, "path": safe_label},
        ) from exc

    for allowed_dir in allowed_dirs:
        allowed_path = Path(allowed_dir).resolve()
        try:
            if _is_within_allowed_dir(resolved, allowed_path):
                return resolved
        except (ValueError, TypeError):
            continue

    raise SecurityError(
        f"Path '{safe_label}' is outside configured WORD_MCP_DIRS.",
        suggestion=(
            "Move the target into an allowed directory or configure "
            "WORD_MCP_DIRS to include its directory."
        ),
        details={"param": param_name, "path": safe_label},
    )


def is_path_in_allowed_directories(file_path: str | Path) -> tuple[bool, str | None]:
    """Check if the given file path is within allowed directories."""
    try:
        resolve_sandboxed_path(file_path)
        return True, None
    except (ValidationError, SecurityError) as exc:
        return False, str(exc)
