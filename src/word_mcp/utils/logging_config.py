"""Runtime logging and environment mode configuration for Word MCP Server."""

from __future__ import annotations

import json
import logging
import os
import sys
from typing import Any


VALID_LOG_LEVELS = ("DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL")
_LOG_LEVEL_ALIASES = {"WARN": "WARNING"}
VALID_LOG_FORMATS = ("text", "json")
_TEXT_LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"


class _JsonLogFormatter(logging.Formatter):
    """Format log records as single-line JSON objects using only the stdlib."""

    def format(self, record: logging.LogRecord) -> str:
        payload: dict[str, Any] = {
            "timestamp": self.formatTime(record, self.datefmt),
            "level": record.levelname,
            "logger": record.name,
            "message": record.getMessage(),
        }
        if record.exc_info:
            payload["exception"] = self.formatException(record.exc_info)
        elif record.exc_text:
            payload["exception"] = record.exc_text
        if record.stack_info:
            payload["stack_info"] = self.formatStack(record.stack_info)
        return json.dumps(payload, ensure_ascii=False)


def is_dev_mode() -> bool:
    """Return True when WORD_MCP_DEV_MODE is enabled."""
    raw = (os.environ.get("WORD_MCP_DEV_MODE") or "false").strip().lower()
    return raw in ("1", "true", "yes", "on")


def resolve_log_level(explicit_level: str | None = None) -> int:
    """Resolve the active logging level from explicit override or WORD_MCP_LOG_LEVEL."""
    raw = (
        (
            explicit_level
            or (os.environ.get("WORD_MCP_LOG_LEVEL") or "").strip()
            or ("DEBUG" if is_dev_mode() else "INFO")
        )
        .strip()
        .upper()
    )
    normalized = _LOG_LEVEL_ALIASES.get(raw, raw)
    if normalized not in VALID_LOG_LEVELS:
        valid = ", ".join(VALID_LOG_LEVELS)
        raise ValueError(
            f"Invalid WORD_MCP_LOG_LEVEL '{raw}'. Expected one of: {valid}."
        )
    return int(getattr(logging, normalized))


def resolve_log_format(explicit_format: str | None = None) -> str:
    """Resolve the active log format from explicit override or WORD_MCP_LOG_FORMAT."""
    raw = (
        (
            explicit_format
            if explicit_format is not None
            else (os.environ.get("WORD_MCP_LOG_FORMAT") or "")
        )
        .strip()
        .lower()
    )
    if not raw:
        return "text"
    if raw not in VALID_LOG_FORMATS:
        valid = ", ".join(VALID_LOG_FORMATS)
        raise ValueError(
            f"Invalid WORD_MCP_LOG_FORMAT '{raw}'. Expected one of: {valid}."
        )
    return raw


def configure_logging(
    log_level: str | None = None,
    log_format: str | None = None,
) -> logging.Logger:
    """Configure the word_mcp logger to write exclusively to sys.stderr."""
    level = resolve_log_level(log_level)
    fmt = resolve_log_format(log_format)
    handler = logging.StreamHandler(sys.stderr)
    formatter: logging.Formatter = (
        _JsonLogFormatter() if fmt == "json" else logging.Formatter(_TEXT_LOG_FORMAT)
    )
    handler.setFormatter(formatter)
    root_logger = logging.getLogger("word_mcp")
    root_logger.handlers.clear()
    root_logger.addHandler(handler)
    root_logger.setLevel(level)
    root_logger.propagate = False
    return root_logger
