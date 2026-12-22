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

import mcp.types as mt
from fastmcp import FastMCP
from fastmcp.exceptions import (
    NotFoundError,
    ToolError,
    ValidationError as FastMCPValidationError,
)
from fastmcp.server.middleware import CallNext, Middleware, MiddlewareContext
from fastmcp.tools.base import ToolResult
from pydantic import ValidationError as PydanticValidationError

from word_mcp import __version__
from word_mcp.config import load_server_config
from word_mcp.exception import ConfigurationError
from word_mcp.exception.exception_core import ValidationError
from word_mcp.exception.exception_tools import ExceptionTool
from word_mcp.tools.register_tools import register_all_tools
from word_mcp.utils.logging_config import (
    configure_logging,
    flush_logging_handlers,
    is_dev_mode,
)


def _is_operation_error_payload(payload: Any) -> bool:
    """Return True when ``payload`` matches the canonical ``OperationError`` dict."""
    return (
        isinstance(payload, dict)
        and payload.get("status") == "error"
        and isinstance(payload.get("error_type"), str)
        and isinstance(payload.get("message"), str)
        and isinstance(payload.get("recoverable"), bool)
    )


def _error_tool_result(exc: Exception) -> ToolResult:
    """Convert an exception into an MCP ``ToolResult(is_error=True)``."""
    payload = ExceptionTool.handle_error(exc)
    return ToolResult(structured_content=payload, is_error=True)


class OperationErrorMiddleware(Middleware):
    """Unify all MCP tool failures into ``is_error=True`` with ``OperationError``."""

    async def on_call_tool(
        self,
        context: MiddlewareContext[mt.CallToolRequestParams],
        call_next: CallNext[mt.CallToolRequestParams, ToolResult],
    ) -> ToolResult:
        try:
            result = await call_next(context)
        except ToolError as exc:
            suggestion = getattr(exc, "suggestion", None)
            details = getattr(exc, "details", None)
            wrapped = ValidationError(
                str(exc),
                suggestion=suggestion if isinstance(suggestion, str) else None,
                details=details if isinstance(details, dict) else None,
            )
            return _error_tool_result(wrapped)
        except (FastMCPValidationError, PydanticValidationError) as exc:
            wrapped = ValidationError(
                str(exc),
                suggestion=(
                    "Review the tool parameter names and types against the tool schema."
                ),
            )
            return _error_tool_result(wrapped)
        except NotFoundError as exc:
            wrapped = ValidationError(
                str(exc),
                suggestion="List available tools to verify the exact tool name.",
            )
            return _error_tool_result(wrapped)
        except Exception as exc:
            error_info = ExceptionTool.get_error_info(exc)
            if error_info["error_type"] == "unknown" and not is_dev_mode():
                return _error_tool_result(
                    RuntimeError("An unexpected internal error occurred.")
                )
            return _error_tool_result(exc)

        if (
            isinstance(result, ToolResult)
            and _is_operation_error_payload(result.structured_content)
            and not result.is_error
        ):
            return ToolResult(
                structured_content=result.structured_content,
                is_error=True,
                meta=result.meta,
            )

        return result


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
            "for large documents inspect with `word_document` actions (`outline` "
            "with `headings_only=True` or `offset`/`max_paragraphs`, `read_range`, "
            "`get_tables`, or paginated `text` with `offset`/`max_chars`) and batch "
            "edits with `word_content` (`batch_edit`). Pass args in `params`; call "
            "`action='help'` (no `params`) to inspect all action schemas in one call."
        )
    else:
        tool_naming_section = (
            "Mode: `full` (43 unprefixed tools, registered once each). "
            "Prefer `build_document`, `create_from_markdown`, and `batch_add_content`; "
            "for large documents inspect with `get_document_outline` (`headings_only=True` "
            "or `offset`/`max_paragraphs`), `read_document_range`, `get_document_tables`, "
            "and `find_text_in_document` before calling paginated `get_document_text` "
            "(`offset`/`max_chars`)."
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

    mcp.add_middleware(OperationErrorMiddleware())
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
