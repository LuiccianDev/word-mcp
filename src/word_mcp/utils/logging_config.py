"""Runtime logging and environment mode configuration for Word MCP Server."""

from __future__ import annotations

import logging
import sys
from typing import TextIO

from word_mcp.config import (
    VALID_LOG_LEVELS as VALID_LOG_LEVELS,
    resolve_dev_mode,
    resolve_log_level_info,
)

_LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"

from word_mcp.utils.path_redaction import PathRedactionFilter


class _WordMcpStderrHandler(logging.StreamHandler[TextIO]):
    """Managed stderr StreamHandler owned by word_mcp logging configuration."""


def is_dev_mode() -> bool:
    """Return True when WORD_MCP_DEV_MODE is enabled."""
    return resolve_dev_mode()


def resolve_log_level(explicit_level: str | None = None) -> int:
    """Resolve the active logging level from explicit override or WORD_MCP_LOG_LEVEL."""
    level, _ = resolve_log_level_info(explicit_level)
    return level


def configure_logging(log_level: str | None = None) -> logging.Logger:
    """Configure word_mcp and root loggers to write exclusively to sys.stderr."""
    level = resolve_log_level(log_level)
    formatter = logging.Formatter(_LOG_FORMAT)
    redaction_filter = PathRedactionFilter()

    app_handler = _WordMcpStderrHandler(sys.stderr)
    app_handler.addFilter(redaction_filter)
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
    root_handler.addFilter(redaction_filter)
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
            except (OSError, ValueError):
                continue
    try:
        sys.stderr.flush()
    except (OSError, ValueError):
        return
