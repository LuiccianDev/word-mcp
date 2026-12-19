"""Runtime logging and environment mode configuration for Word MCP Server."""

from __future__ import annotations

import logging
import os
import sys
from typing import TextIO


VALID_LOG_LEVELS = ("DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL")
_LOG_LEVEL_ALIASES = {"WARN": "WARNING"}
_LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"


class _WordMcpStderrHandler(logging.StreamHandler[TextIO]):
    """Managed stderr StreamHandler owned by word_mcp logging configuration."""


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


def configure_logging(log_level: str | None = None) -> logging.Logger:
    """Configure word_mcp and root loggers to write exclusively to sys.stderr."""
    level = resolve_log_level(log_level)
    formatter = logging.Formatter(_LOG_FORMAT)

    app_handler = _WordMcpStderrHandler(sys.stderr)
    app_handler.setFormatter(formatter)
    app_logger = logging.getLogger("word_mcp")
    app_logger.handlers.clear()
    app_logger.addHandler(app_handler)
    app_logger.setLevel(level)
    app_logger.propagate = False

    root_logger = logging.getLogger()
    for existing in list(root_logger.handlers):
        if isinstance(existing, _WordMcpStderrHandler):
            root_logger.removeHandler(existing)
        elif isinstance(existing, logging.StreamHandler) and getattr(
            existing, "stream", None
        ) in (sys.stdout, sys.__stdout__):
            existing.setStream(sys.stderr)

    root_handler = _WordMcpStderrHandler(sys.stderr)
    root_handler.setFormatter(formatter)
    root_logger.addHandler(root_handler)
    root_logger.setLevel(level)

    return app_logger


def flush_logging_handlers() -> None:
    """Flush all handlers attached to word_mcp and root loggers as well as stderr."""
    for target in (logging.getLogger("word_mcp"), logging.getLogger()):
        for handler in list(target.handlers):
            try:
                handler.flush()
            except Exception:
                pass
    try:
        sys.stderr.flush()
    except Exception:
        pass
