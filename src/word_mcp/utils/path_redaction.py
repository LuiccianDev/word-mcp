"""Centralized path redaction and log filtering for Word MCP Server.

Redacts absolute host paths and configured ``WORD_MCP_DIRS`` prefixes from
error messages, structured error details, and ``stderr`` log records/tracebacks
while preserving actionable sandbox-relative paths or basenames.
"""

from __future__ import annotations

import logging
import os
import re
import traceback
from collections.abc import Sequence
from pathlib import Path
from typing import Any


_REDACTED_PLACEHOLDER = "<redacted-path>"
_SANDBOX_ROOT_LABEL = "<sandbox>"

_PATH_DETAIL_KEYS: frozenset[str] = frozenset(
    {
        "path",
        "filename",
        "file_path",
        "source",
        "destination",
        "directory",
        "dir",
        "metadata_path",
        "output_filename",
        "destination_filename",
        "image_path",
    }
)

_WINDOWS_DRIVE_RE = re.compile(r"^[A-Za-z]:/")
_QUOTED_ABS_PATH_RE = re.compile(
    r"""(?P<quote>['"])(?P<path>(?:\\\\[.?]\\|//[.?]/|\\\\[A-Za-z0-9._-]+\\|//[A-Za-z0-9._-]+/|[A-Za-z]:[\\/]|/(?:[^/\r\n'"]+/)[^/\r\n'"]*)[^'"\r\n]*)(?P=quote)"""
)
_WIN_DEVICE_RE = re.compile(r"""(?:\\\\[.?]\\|//[.?]/)[^\s'"<>|:,;)\]]+""")
_UNC_PATH_RE = re.compile(
    r"""(?<![A-Za-z0-9:+-])(?:\\\\[A-Za-z0-9._-]+\\[A-Za-z0-9._$-]+(?:\\[^\s'"<>|:,;)\]]*)*|//[A-Za-z0-9._-]+/[A-Za-z0-9._$-]+(?:/[^\s'"<>|:,;)\]]*)*)"""
)
_WIN_DRIVE_PATH_RE = re.compile(r"""(?<![A-Za-z0-9_])[A-Za-z]:[\\/][^\s'"<>|:,;)\]]*""")
_POSIX_ABS_PATH_RE = re.compile(
    r"""(?<![A-Za-z0-9_.:+-])/(?:[^/\s'"<>|:,;)\]]+/)+[^/\s'"<>|:,;)\]]*"""
)
_TRAILING_PUNCT = ".,;:)]}"


def _resolve_allowed_dirs(allowed_dirs: Sequence[str] | None) -> list[str]:
    """Return configured allowed directories without creating import cycles."""
    if allowed_dirs is not None:
        return [d for d in allowed_dirs if d]
    from word_mcp.exception.exception_core import ConfigurationError
    from word_mcp.utils.security import get_allowed_directories

    try:
        return get_allowed_directories()
    except ConfigurationError:
        return []


def _extract_safe_basename(normalized_path: str) -> str:
    """Return a safe filename leaf from a slash-normalized path string."""
    cleaned = normalized_path.replace("\x00", "").rstrip("/")
    if not cleaned:
        return _REDACTED_PLACEHOLDER
    if cleaned.startswith(("//./", "//?/")):
        parts = [p for p in cleaned[4:].split("/") if p]
        return parts[-1] if parts else _REDACTED_PLACEHOLDER
    if cleaned.startswith("//"):
        parts = [p for p in cleaned.lstrip("/").split("/") if p]
        # Only expose a filename leaf beyond //server/share; never expose server/share alone.
        if len(parts) >= 3:
            return parts[-1]
        return _REDACTED_PLACEHOLDER
    if _WINDOWS_DRIVE_RE.match(cleaned):
        parts = [p for p in cleaned[3:].split("/") if p]
        return parts[-1] if parts else _REDACTED_PLACEHOLDER
    parts = [p for p in cleaned.split("/") if p and p not in (".", "..")]
    return parts[-1] if parts else _REDACTED_PLACEHOLDER


def _relative_from_slash_prefix(
    normalized_path: str, allowed_dirs: Sequence[str], *, case_insensitive: bool
) -> str | None:
    """Return a sandbox-relative POSIX label if normalized_path lies inside an allowed_dir."""
    norm_target = normalized_path.rstrip("/")
    target_cmp = norm_target.lower() if case_insensitive else norm_target
    candidates = sorted(
        (d.replace("\\", "/").rstrip("/") for d in allowed_dirs if d),
        key=len,
        reverse=True,
    )
    for norm_allowed in candidates:
        if not norm_allowed:
            continue
        allowed_cmp = norm_allowed.lower() if case_insensitive else norm_allowed
        if target_cmp == allowed_cmp:
            return _SANDBOX_ROOT_LABEL
        if target_cmp.startswith(f"{allowed_cmp}/"):
            rel = norm_target[len(norm_allowed) + 1 :]
            if rel and ".." not in rel.split("/"):
                return rel
    return None


def redact_path(
    path: str | os.PathLike[str] | None,
    *,
    allowed_dirs: Sequence[str] | None = None,
) -> str:
    """Convert a path into a sandbox-relative label (inside sandbox) or basename (outside).

    Handles POSIX paths, Windows drive paths, UNC paths, Win32 device/extended
    namespace paths, traversal paths, and paths with embedded NUL bytes.
    """
    if path is None:
        return ""
    raw = os.fspath(path)
    if not raw or not raw.strip():
        return ""

    dirs = _resolve_allowed_dirs(allowed_dirs)
    normalized = raw.replace("\\", "/")

    # Win32 device / extended namespace paths are always treated as outside the sandbox.
    if normalized.startswith(("//./", "//?/")):
        return _extract_safe_basename(normalized)

    # UNC paths: check against allowed UNC prefixes, otherwise basename only.
    if normalized.startswith("//"):
        rel = _relative_from_slash_prefix(normalized, dirs, case_insensitive=True)
        if rel is not None:
            return rel
        return _extract_safe_basename(normalized)

    # Windows drive paths (e.g. C:\foo\bar.docx or C:/foo/bar.docx).
    if _WINDOWS_DRIVE_RE.match(normalized):
        rel = _relative_from_slash_prefix(normalized, dirs, case_insensitive=True)
        if rel is not None:
            return rel
        return _extract_safe_basename(normalized)

    # Paths with embedded NUL bytes cannot be passed to Path.resolve().
    if "\x00" in raw:
        return _extract_safe_basename(normalized)

    try:
        resolved = Path(raw).resolve()
    except (OSError, ValueError):
        return _extract_safe_basename(normalized)

    resolved_allowed: list[Path] = []
    for allowed_dir in dirs:
        try:
            resolved_allowed.append(Path(allowed_dir).resolve())
        except (OSError, ValueError):
            continue
    resolved_allowed.sort(key=lambda p: len(str(p)), reverse=True)

    for allowed_path in resolved_allowed:
        try:
            if resolved == allowed_path:
                return _SANDBOX_ROOT_LABEL
            if resolved.is_relative_to(allowed_path):
                return resolved.relative_to(allowed_path).as_posix()
        except (ValueError, TypeError):
            continue

    return _extract_safe_basename(normalized)


def _collect_scrub_prefixes(allowed_dirs: Sequence[str]) -> list[tuple[str, bool]]:
    """Return (prefix, is_sandbox) pairs sorted longest-first for text scrubbing."""
    prefixes: dict[str, bool] = {}

    def _add(raw_dir: str, is_sandbox: bool) -> None:
        cleaned = raw_dir.strip()
        if not cleaned or cleaned in ("/", "\\", ".", "./", ".\\"):
            return
        native = cleaned.rstrip("/\\")
        if native and native not in ("/", "\\"):
            prefixes[native] = prefixes.get(native, False) or is_sandbox
            slashed = native.replace("\\", "/")
            prefixes[slashed] = prefixes.get(slashed, False) or is_sandbox

    for d in allowed_dirs:
        _add(d, True)

    # Also include raw WORD_MCP_DIRS / MCP_ALLOWED_DIRECTORIES entries in case
    # a symlinked directory path differs from its resolved path.
    raw_env = (
        os.environ.get("WORD_MCP_DIRS")
        or os.environ.get("MCP_ALLOWED_DIRECTORIES")
        or ""
    )
    for entry in raw_env.split(","):
        stripped = entry.strip()
        if stripped and (
            stripped.startswith(("/", "\\"))
            or _WINDOWS_DRIVE_RE.match(stripped.replace("\\", "/"))
        ):
            _add(stripped, True)

    try:
        home = str(Path.home())
        if home and home not in ("/", "\\"):
            _add(home, False)
    except (OSError, RuntimeError):
        pass

    return sorted(prefixes.items(), key=lambda item: len(item[0]), reverse=True)


def _strip_trailing_punct(token: str) -> tuple[str, str]:
    idx = len(token)
    while idx > 0 and token[idx - 1] in _TRAILING_PUNCT:
        idx -= 1
    return token[:idx], token[idx:]


def sanitize_text(
    text: str,
    *,
    allowed_dirs: Sequence[str] | None = None,
) -> str:
    """Scrub configured WORD_MCP_DIRS, home prefixes, and absolute paths from text."""
    if not text:
        return text

    dirs = _resolve_allowed_dirs(allowed_dirs)
    result = text

    # 1. Scrub quoted absolute paths first so paths containing spaces are redacted intact.
    def _replace_quoted(match: re.Match[str]) -> str:
        quote = match.group("quote")
        candidate = match.group("path")
        redacted = redact_path(candidate, allowed_dirs=dirs)
        return f"{quote}{redacted}{quote}"

    result = _QUOTED_ABS_PATH_RE.sub(_replace_quoted, result)

    # 2. Scrub configured sandbox and home prefixes directly (handles unquoted paths).
    for prefix, is_sandbox in _collect_scrub_prefixes(dirs):
        escaped = re.escape(prefix)
        flags = (
            re.IGNORECASE if _WINDOWS_DRIVE_RE.match(prefix.replace("\\", "/")) else 0
        )
        # Prefix followed by separator -> strip prefix to leave relative path.
        if is_sandbox:
            result = re.sub(rf"{escaped}[\\/]+", "", result, flags=flags)
            result = re.sub(
                rf"{escaped}(?=$|[\s'\"<>|:,;)\]])",
                _SANDBOX_ROOT_LABEL,
                result,
                flags=flags,
            )
        else:
            result = re.sub(rf"{escaped}[\\/]+", "", result, flags=flags)
            result = re.sub(
                rf"{escaped}(?=$|[\s'\"<>|:,;)\]])",
                _REDACTED_PLACEHOLDER,
                result,
                flags=flags,
            )

    # 3. Scrub remaining Win32 device, UNC, Windows drive, and POSIX absolute paths.
    def _replace_token(match: re.Match[str]) -> str:
        raw_token = match.group(0)
        core, trailing = _strip_trailing_punct(raw_token)
        if not core:
            return raw_token
        return f"{redact_path(core, allowed_dirs=dirs)}{trailing}"

    result = _WIN_DEVICE_RE.sub(_replace_token, result)
    result = _UNC_PATH_RE.sub(_replace_token, result)
    result = _WIN_DRIVE_PATH_RE.sub(_replace_token, result)
    result = _POSIX_ABS_PATH_RE.sub(_replace_token, result)

    return result


def _is_path_key(key: str) -> bool:
    lowered = key.lower()
    return lowered in _PATH_DETAIL_KEYS or lowered.endswith(
        ("_path", "_dir", "_file", "_filename")
    )


def redact_details(
    details: dict[str, Any] | None,
    *,
    allowed_dirs: Sequence[str] | None = None,
) -> dict[str, Any] | None:
    """Recursively redact path-like values and raw path text inside error details."""
    if details is None:
        return None
    dirs = _resolve_allowed_dirs(allowed_dirs)

    def _redact_value(key: str | None, value: Any) -> Any:
        if isinstance(value, Path):
            return redact_path(value, allowed_dirs=dirs)
        if isinstance(value, str):
            if key is not None and _is_path_key(key):
                return redact_path(value, allowed_dirs=dirs)
            return sanitize_text(value, allowed_dirs=dirs)
        if isinstance(value, dict):
            return {k: _redact_value(str(k), v) for k, v in value.items()}
        if isinstance(value, list):
            return [_redact_value(key, item) for item in value]
        if isinstance(value, tuple):
            return tuple(_redact_value(key, item) for item in value)
        return value

    return {k: _redact_value(str(k), v) for k, v in details.items()}


class PathRedactionFilter(logging.Filter):
    """Logging filter that redacts host paths from log messages and tracebacks."""

    def filter(self, record: logging.LogRecord) -> bool:
        try:
            rendered = record.getMessage()
        except Exception:
            rendered = str(record.msg)
        record.msg = sanitize_text(rendered)
        record.args = None

        if record.exc_text:
            record.exc_text = sanitize_text(record.exc_text)
        elif record.exc_info and isinstance(record.exc_info, tuple):
            formatted_tb = "".join(traceback.format_exception(*record.exc_info)).rstrip(
                "\n"
            )
            record.exc_text = sanitize_text(formatted_tb)

        if record.stack_info:
            record.stack_info = sanitize_text(record.stack_info)

        return True
