"""Centralized runtime environment configuration loading and validation.

Loads, normalizes, and validates all Word MCP Server environment variables in a
single pass during server startup, using only the Python standard library.
"""

from __future__ import annotations

import json
import logging
import os
import re
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path

from word_mcp.exception.exception_core import ConfigurationError


DEFAULT_ALLOWED_DIR = "./documents"
DEFAULT_TOOL_MODE = "compound"

VALID_LOG_LEVELS: tuple[str, ...] = ("DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL")
_LOG_LEVEL_ALIASES: dict[str, str] = {"WARN": "WARNING"}

TRUE_BOOLEAN_VALUES: tuple[str, ...] = ("1", "true", "yes", "on")
FALSE_BOOLEAN_VALUES: tuple[str, ...] = ("0", "false", "no", "off")

_TOOL_MODE_ALIASES: dict[str, str] = {
    "compound": "compound",
    "full": "full",
    "granular": "full",
}

_UNESCAPED_COMMA_RE = re.compile(r"(?<!\\),")


@dataclass(frozen=True)
class ServerConfig:
    """Validated runtime configuration for Word MCP Server."""

    allowed_dirs: tuple[str, ...]
    tool_mode: str
    dev_mode: bool
    log_level: int
    log_level_name: str
    warnings: tuple[str, ...] = ()


def _get_env_with_fallback(
    env: Mapping[str, str],
    primary: str,
    fallback: str | None = None,
) -> tuple[str | None, str | None]:
    """Return ``(trimmed_value, source_var)`` for *primary* or *fallback*.

    Whitespace-only values are treated as unset so legacy fallbacks and
    defaults are never blocked by blank environment variables.
    """
    raw_primary = env.get(primary)
    if raw_primary is not None and raw_primary.strip():
        return raw_primary.strip(), primary

    if fallback is not None:
        raw_fallback = env.get(fallback)
        if raw_fallback is not None and raw_fallback.strip():
            return raw_fallback.strip(), fallback

    return None, None


def _path_exists_safely(raw_path: str) -> bool:
    """Return True if *raw_path* exists on disk, ignoring OS path syntax errors."""
    try:
        return Path(raw_path).exists()
    except OSError:
        return False


def _is_dir_safely(raw_path: str) -> bool:
    """Return True if *raw_path* is an existing directory, ignoring OS errors."""
    try:
        return Path(raw_path).is_dir()
    except OSError:
        return False


def parse_allowed_directories(
    raw_value: str,
    *,
    source_var: str = "WORD_MCP_DIRS",
) -> list[str]:
    """Parse raw directory list supporting JSON arrays, paths with commas, and legacy CSV.

    Precedence order:
    1. JSON array format (``["/path/Acme, Inc", "/other"]``).
    2. Whole value existing as a single path on disk (preserves commas in names).
    3. Native OS path separator (``os.pathsep``: ``:`` on POSIX, ``;`` on Windows).
    4. Escaped commas (``\\,``) split on unescaped commas.
    5. Classic comma-separated values for backwards compatibility.
    """
    raw = raw_value.strip()
    if not raw:
        return []

    # 1. JSON array format
    if raw.startswith("["):
        try:
            parsed = json.loads(raw)
        except json.JSONDecodeError as exc:
            if _is_dir_safely(raw):
                return [raw]
            raise ConfigurationError(
                f"Invalid JSON array in {source_var}: {exc.msg}.",
                suggestion=(
                    f"Provide a valid JSON array of directory paths (e.g. '[\"/path/to/docs\"]'), "
                    f"use '{os.pathsep}' as separator, or pass comma-separated paths."
                ),
                details={"env_var": source_var, "value": raw_value},
            ) from exc

        if not isinstance(parsed, list) or not all(
            isinstance(item, str) for item in parsed
        ):
            raise ConfigurationError(
                f"Invalid {source_var}: JSON configuration must be an array of strings.",
                suggestion=(
                    'Set WORD_MCP_DIRS to a JSON array of directory path strings, e.g. \'["/path/a", "/path/b"]\'.'
                ),
                details={"env_var": source_var, "value": raw_value},
            )
        return [item.strip() for item in parsed if item.strip()]

    # 2. Existing single path on disk (preserves folder or file names containing commas)
    if _path_exists_safely(raw):
        return [raw]

    # 3. Native OS path separator (os.pathsep)
    if os.pathsep in raw:
        return [part.strip() for part in raw.split(os.pathsep) if part.strip()]

    # 4. Escaped commas (\,)
    if r"\," in raw:
        parts = _UNESCAPED_COMMA_RE.split(raw)
        return [
            part.replace(r"\,", ",").strip()
            for part in parts
            if part.replace(r"\,", ",").strip()
        ]

    # 5. Classic comma-separated fallback
    return [part.strip() for part in raw.split(",") if part.strip()]


def resolve_allowed_directories(
    env: Mapping[str, str] | None = None,
) -> tuple[list[str], list[str]]:
    """Resolve and validate allowed directories from environment variables.

    Reads ``WORD_MCP_DIRS`` (falling back to legacy ``MCP_ALLOWED_DIRECTORIES``)
    after trimming whitespace. Defaults to ``['./documents']`` when neither
    variable has a non-whitespace value.

    Returns:
        A ``(allowed_dirs, warnings)`` tuple where ``allowed_dirs`` contains
        resolved absolute directory paths and ``warnings`` contains non-fatal
        startup warnings (e.g. directories that do not yet exist on disk).

    Raises:
        ConfigurationError: If an explicit configuration resolves to zero valid
            directories or if any configured entry points to a regular file.
    """
    source_env = os.environ if env is None else env
    raw_value, source_var = _get_env_with_fallback(
        source_env, "WORD_MCP_DIRS", "MCP_ALLOWED_DIRECTORIES"
    )

    if raw_value is None or source_var is None:
        raw_entries = [DEFAULT_ALLOWED_DIR]
        effective_var = "WORD_MCP_DIRS"
    else:
        raw_entries = parse_allowed_directories(raw_value, source_var=source_var)
        effective_var = source_var
        if not raw_entries:
            raise ConfigurationError(
                f"{effective_var} resolved to zero valid directories.",
                suggestion=(
                    f"Configure {effective_var} with one or more directory paths, "
                    "or unset it to use the default './documents' directory."
                ),
                details={"env_var": effective_var, "value": raw_value},
            )

    resolved_dirs: list[str] = []
    seen: set[str] = set()
    warnings: list[str] = []

    for entry in raw_entries:
        try:
            resolved_path = Path(entry).expanduser().resolve()
        except (OSError, ValueError) as exc:
            raise ConfigurationError(
                f"Invalid directory path {entry!r} in {effective_var}: {exc}",
                suggestion=f"Provide valid directory paths in {effective_var}.",
                details={"env_var": effective_var, "path": entry},
            ) from exc

        resolved_str = str(resolved_path)
        if resolved_str in seen:
            continue
        seen.add(resolved_str)

        try:
            exists = resolved_path.exists()
            is_dir = resolved_path.is_dir() if exists else False
        except OSError as exc:
            warnings.append(
                f"Unable to inspect configured directory '{resolved_str}' "
                f"from {effective_var}: {exc}"
            )
            resolved_dirs.append(resolved_str)
            continue

        if exists and not is_dir:
            raise ConfigurationError(
                f"Configured {effective_var} entry '{resolved_str}' points to a file, "
                "not a directory.",
                suggestion=(
                    f"Configure {effective_var} with directory paths only (not individual files)."
                ),
                details={"env_var": effective_var, "path": resolved_str},
            )

        if not exists:
            warnings.append(
                f"Configured directory in {effective_var} does not exist yet: '{resolved_str}'"
            )

        resolved_dirs.append(resolved_str)

    return resolved_dirs, warnings


def resolve_dev_mode(env: Mapping[str, str] | None = None) -> bool:
    """Parse and strictly validate ``WORD_MCP_DEV_MODE``.

    Accepted true values: ``1``, ``true``, ``yes``, ``on`` (case-insensitive).
    Accepted false values: ``0``, ``false``, ``no``, ``off``, or empty/unset.
    """
    source_env = os.environ if env is None else env
    raw = source_env.get("WORD_MCP_DEV_MODE")
    if raw is None:
        return False

    normalized = raw.strip().lower()
    if normalized == "" or normalized in FALSE_BOOLEAN_VALUES:
        return False
    if normalized in TRUE_BOOLEAN_VALUES:
        return True

    valid_true = ", ".join(TRUE_BOOLEAN_VALUES)
    valid_false = ", ".join(FALSE_BOOLEAN_VALUES)
    raise ConfigurationError(
        f"Invalid WORD_MCP_DEV_MODE={raw.strip()!r}. "
        f"Expected one of true values ({valid_true}) or false values ({valid_false}, or empty).",
        suggestion=(
            f"Set WORD_MCP_DEV_MODE to one of: {valid_true}, {valid_false}, or leave it empty."
        ),
        details={"env_var": "WORD_MCP_DEV_MODE", "value": raw},
    )


def resolve_tool_mode(env: Mapping[str, str] | None = None) -> str:
    """Resolve and validate tool surface mode from ``WORD_MCP_TOOLS`` / ``WORD_MCP_TOOL_MODE``."""
    source_env = os.environ if env is None else env
    raw_mode, source_var = _get_env_with_fallback(
        source_env, "WORD_MCP_TOOLS", "WORD_MCP_TOOL_MODE"
    )
    if raw_mode is None or source_var is None:
        return DEFAULT_TOOL_MODE

    mode = raw_mode.lower()
    normalized = _TOOL_MODE_ALIASES.get(mode)
    if normalized is None:
        raise ConfigurationError(
            f"Invalid {source_var}={mode!r}. "
            "Expected one of: compound, full (alias: granular).",
            suggestion=f"Set {source_var} to 'compound' or 'full' (alias: 'granular').",
            details={"env_var": source_var, "value": raw_mode},
        )
    return normalized


def resolve_log_level_info(
    explicit_level: str | None = None,
    *,
    dev_mode: bool | None = None,
    env: Mapping[str, str] | None = None,
) -> tuple[int, str]:
    """Resolve numeric logging level and canonical level name."""
    source_env = os.environ if env is None else env

    if explicit_level is not None and explicit_level.strip():
        raw = explicit_level.strip().upper()
    else:
        env_level, _ = _get_env_with_fallback(source_env, "WORD_MCP_LOG_LEVEL")
        if env_level is not None:
            raw = env_level.upper()
        else:
            effective_dev_mode = (
                dev_mode if dev_mode is not None else resolve_dev_mode(source_env)
            )
            raw = "DEBUG" if effective_dev_mode else "INFO"

    normalized = _LOG_LEVEL_ALIASES.get(raw, raw)
    if normalized not in VALID_LOG_LEVELS:
        valid = ", ".join(VALID_LOG_LEVELS)
        raise ConfigurationError(
            f"Invalid WORD_MCP_LOG_LEVEL '{raw}'. Expected one of: {valid}.",
            suggestion=f"Set WORD_MCP_LOG_LEVEL to one of: {valid}.",
            details={"env_var": "WORD_MCP_LOG_LEVEL", "value": raw},
        )
    return int(getattr(logging, normalized)), normalized


def load_server_config(env: Mapping[str, str] | None = None) -> ServerConfig:
    """Load, normalize, and validate all server environment variables in one pass."""
    source_env = os.environ if env is None else env
    dev_mode = resolve_dev_mode(source_env)
    log_level, log_level_name = resolve_log_level_info(
        dev_mode=dev_mode, env=source_env
    )
    tool_mode = resolve_tool_mode(source_env)
    allowed_dirs, warnings = resolve_allowed_directories(source_env)
    return ServerConfig(
        allowed_dirs=tuple(allowed_dirs),
        tool_mode=tool_mode,
        dev_mode=dev_mode,
        log_level=log_level,
        log_level_name=log_level_name,
        warnings=tuple(warnings),
    )
