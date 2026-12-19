"""
Main entry point for the Word Document MCP Server.

Acts as the central controller for the MCP server that handles Word document operations.
"""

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
from word_mcp.exception.exception_core import ValidationError
from word_mcp.exception.exception_tools import ExceptionTool
from word_mcp.tools.register_tools import get_tool_mode, register_all_tools
from word_mcp.utils.logging_config import configure_logging, is_dev_mode
from word_mcp.utils.security import get_allowed_directories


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
    logger = configure_logging()
    tool_mode = get_tool_mode()
    allowed_dirs = get_allowed_directories()
    dirs_list = "\n".join([f"- `{d}`" for d in allowed_dirs])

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

    mcp = FastMCP(
        name="word_mcp",
        instructions=(
            "Word MCP Server (.docx manipulation over local stdio).\n"
            f"- {tool_naming_section}\n"
            "- Security: strictly restricted to these allowed directories "
            "(default here when no absolute path is given):\n"
            f"{dirs_list}\n"
            "- Protection uses `msoffcrypto` encryption; signature markers store a "
            "SHA-256 integrity hash (not a cryptographic signature). "
            "Footnote-to-endnote conversion is one-way."
        ),
        on_duplicate="error",
    )

    mcp.add_middleware(OperationErrorMiddleware())
    register_all_tools(mcp)
    logger.info(
        "Starting Word MCP Server v%s (dev_mode=%s)", __version__, is_dev_mode()
    )
    logger.debug("Allowed directories: %s", allowed_dirs)

    return mcp


if __name__ == "__main__":
    mcp = create_server()
    mcp.run(transport="stdio")
