"""Runtime logging and environment mode configuration for Word MCP Server."""

from __future__ import annotations

import logging
import sys

from word_mcp.config import (
    VALID_LOG_LEVELS as VALID_LOG_LEVELS,
    resolve_dev_mode,
    resolve_log_level_info,
)


def is_dev_mode() -> bool:
    """Return True when WORD_MCP_DEV_MODE is enabled."""
    return resolve_dev_mode()


def resolve_log_level(explicit_level: str | None = None) -> int:
    """Resolve the active logging level from explicit override or WORD_MCP_LOG_LEVEL."""
    level, _ = resolve_log_level_info(explicit_level)
    return level


def configure_logging(log_level: str | None = None) -> logging.Logger:
    """Configure the word_mcp logger to write exclusively to sys.stderr."""
    level = resolve_log_level(log_level)
    handler = logging.StreamHandler(sys.stderr)
    handler.setFormatter(
        logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")
    )
    root_logger = logging.getLogger("word_mcp")
    root_logger.handlers.clear()
    root_logger.addHandler(handler)
    root_logger.setLevel(level)
    root_logger.propagate = False
    return root_logger
