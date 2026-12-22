"""
Main entry point for the Word Document MCP Server.

Acts as the central controller for the MCP server that handles Word document operations.
"""

from __future__ import annotations

import os
import signal
import sys
import threading
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from types import FrameType
from typing import Any

from fastmcp import FastMCP

from word_mcp import __version__
from word_mcp.config import load_server_config
from word_mcp.exception import ConfigurationError
from word_mcp.tools.register_tools import register_all_tools
from word_mcp.utils.logging_config import configure_logging, flush_logging_handlers


def create_server() -> FastMCP:
    """Create and configure the Word MCP Server."""
    config = load_server_config()
    logger = configure_logging(config.log_level_name)
    for warning in config.warnings:
        logger.warning("%s", warning)

    tool_mode = config.tool_mode
    dev_mode = config.dev_mode
    allowed_dirs = list(config.allowed_dirs)
    dir_count = len(allowed_dirs)
    dir_noun = "directory" if dir_count == 1 else "directories"

    if tool_mode == "compound":
        tool_naming_section = (
            "Mode: `compound` (9 tools). Prefer single-pass `build_document`, "
            "`create_from_markdown`, and `batch_add_content` for generation; "
            "for large documents inspect with `word_document` actions (`outline`, "
            "`read_range`, `get_tables`) and batch edits with `word_content` "
            "(`batch_edit`). Pass args in `params`; call `action='help'` (no `params`) "
            "to inspect all action schemas in one call."
        )
    else:
        tool_naming_section = (
            "Mode: `full` (40 unprefixed tools, registered once each). "
            "Prefer `build_document`, `create_from_markdown`, and `batch_add_content`; "
            "for large documents inspect with `get_document_outline` and "
            "`find_text_in_document` before calling `get_document_text`."
        )

    @asynccontextmanager
    async def server_lifespan(_server: FastMCP) -> AsyncIterator[None]:
        logger.info(
            "Word MCP Server v%s stdio lifespan started (tool_mode=%s, dev_mode=%s)",
            __version__,
            tool_mode,
            dev_mode,
        )
        try:
            yield
        finally:
            logger.info("Word MCP Server v%s shutting down", __version__)
            flush_logging_handlers()

    mcp = FastMCP(
        name="word_mcp",
        instructions=(
            "Word MCP Server (.docx manipulation over local stdio).\n"
            f"- {tool_naming_section}\n"
            f"- Security: strictly restricted to {dir_count} configured "
            f"WORD_MCP_DIRS {dir_noun} (relative paths resolve against the first "
            "directory in `WORD_MCP_DIRS`; `~` expands to the user's home directory; "
            "use `list_available_documents` to discover accessible files).\n"
            "- Protection uses `msoffcrypto` encryption; signature markers store a "
            "SHA-256 integrity hash (not a cryptographic signature). "
            "Footnote-to-endnote conversion is one-way."
        ),
        lifespan=server_lifespan,
        on_duplicate="error",
    )

    register_all_tools(mcp, tool_mode=tool_mode)
    logger.info("Starting Word MCP Server v%s (dev_mode=%s)", __version__, dev_mode)
    logger.debug("Configured WORD_MCP_DIRS count: %d", dir_count)

    return mcp


def _install_shutdown_signal_handlers() -> list[tuple[int, Any]]:
    """Install SIGTERM handler that triggers clean asyncio shutdown on the main thread.

    SIGINT is intentionally left at ``signal.default_int_handler`` so that
    ``asyncio.Runner`` (used by ``anyio.run``) installs its own async-safe
    cancellation handler instead of raising ``KeyboardInterrupt`` mid-coroutine.
    """
    if threading.current_thread() is not threading.main_thread():
        return []

    previous: list[tuple[int, Any]] = []

    sigterm = getattr(signal, "SIGTERM", None)
    if sigterm is None:
        return previous

    def _handle_sigterm(_signum: int, _frame: FrameType | None) -> None:
        if os.name != "nt" and hasattr(signal, "SIGINT"):
            signal.raise_signal(signal.SIGINT)
            return
        raise KeyboardInterrupt

    try:
        prev = signal.getsignal(sigterm)
        signal.signal(sigterm, _handle_sigterm)
        previous.append((int(sigterm), prev))
    except (OSError, ValueError):
        pass

    return previous


def _restore_signal_handlers(previous: list[tuple[int, Any]]) -> None:
    """Restore previously installed signal handlers."""
    for sig, handler in previous:
        try:
            signal.signal(sig, handler)
        except (OSError, ValueError):
            continue


def run_stdio_server() -> None:
    """Create and run the Word MCP server over stdio with lifecycle and error handling."""
    try:
        mcp = create_server()
    except ConfigurationError as exc:
        print(f"Configuration error: {exc}", file=sys.stderr, flush=True)
        if exc.suggestion:
            print(f"Suggestion: {exc.suggestion}", file=sys.stderr, flush=True)
        raise SystemExit(1) from None
    except ValueError as exc:
        print(f"Configuration error: {exc}", file=sys.stderr, flush=True)
        raise SystemExit(2) from None

    previous_handlers = _install_shutdown_signal_handlers()
    try:
        mcp.run(transport="stdio", show_banner=False)
    except KeyboardInterrupt:
        pass
    finally:
        _restore_signal_handlers(previous_handlers)
        flush_logging_handlers()


if __name__ == "__main__":
    run_stdio_server()
