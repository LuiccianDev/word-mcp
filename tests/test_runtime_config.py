"""Behavioral tests for runtime logging and environment configuration."""

import asyncio
import io
import json
import logging
import os
import unittest
from contextlib import redirect_stderr, redirect_stdout


class TestRuntimeConfig(unittest.TestCase):
    """Verify LOG_LEVEL and DEV_MODE behavior and stderr-only logging."""

    def setUp(self) -> None:
        self._env_backup = os.environ.copy()
        for key in (
            "WORD_MCP_LOG_LEVEL",
            "WORD_MCP_LOG_FORMAT",
            "WORD_MCP_DEV_MODE",
            "WORD_MCP_TOOLS",
        ):
            os.environ.pop(key, None)
        logger = logging.getLogger("word_mcp")
        self._orig_handlers = logger.handlers[:]
        self._orig_level = logger.level
        self._orig_propagate = logger.propagate

    def tearDown(self) -> None:
        os.environ.clear()
        os.environ.update(self._env_backup)
        logger = logging.getLogger("word_mcp")
        logger.handlers[:] = self._orig_handlers
        logger.setLevel(self._orig_level)
        logger.propagate = self._orig_propagate

    def test_configure_logging_writes_only_to_stderr(self) -> None:
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_LOG_LEVEL"] = "INFO"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            logger = configure_logging()
            logger.info("startup check")

        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertIn("startup check", stderr_buf.getvalue())
        self.assertEqual(logger.level, logging.INFO)

    def test_warn_alias_and_whitespace_handling(self) -> None:
        from word_mcp.utils.logging_config import resolve_log_level

        os.environ["WORD_MCP_LOG_LEVEL"] = "  warn  "
        self.assertEqual(resolve_log_level(), logging.WARNING)

    def test_dev_mode_defaults_log_level_to_debug(self) -> None:
        from word_mcp.utils.logging_config import is_dev_mode, resolve_log_level

        os.environ.pop("WORD_MCP_LOG_LEVEL", None)
        os.environ["WORD_MCP_DEV_MODE"] = "true"
        self.assertTrue(is_dev_mode())
        self.assertEqual(resolve_log_level(), logging.DEBUG)

    def test_invalid_log_level_raises_value_error(self) -> None:
        from word_mcp.utils.logging_config import resolve_log_level

        os.environ["WORD_MCP_LOG_LEVEL"] = "VERBOSE"
        with self.assertRaises(ValueError):
            resolve_log_level()

    def test_create_server_configures_logging_to_stderr(self) -> None:
        from word_mcp.server import create_server

        os.environ["WORD_MCP_LOG_LEVEL"] = "INFO"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            create_server()

        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertIn("Starting Word MCP Server", stderr_buf.getvalue())

    def test_exception_tool_logs_traceback_for_wrapped_exception_in_dev_mode(
        self,
    ) -> None:
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_DEV_MODE"] = "true"
        stderr_buf = io.StringIO()
        with redirect_stderr(stderr_buf):
            configure_logging()
            try:
                raise RuntimeError("boom")
            except RuntimeError:
                res = ExceptionTool.handle_error(
                    ValueError("bad input"),
                    operation="unit_test",
                )

        output = stderr_buf.getvalue()
        self.assertEqual(res["status"], "error")
        self.assertIn("bad input", output)
        self.assertIn("unit_test", output)
        self.assertIn("Traceback (most recent call last):", output)
        self.assertIn("RuntimeError: boom", output)

    def test_exception_tool_logs_error_without_traceback_in_default_mode(
        self,
    ) -> None:
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            try:
                raise FileNotFoundError("missing.docx")
            except FileNotFoundError as exc:
                res = ExceptionTool.handle_error(
                    exc,
                    filename="missing.docx",
                    operation="get_document_info",
                )

        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertEqual(res["status"], "error")
        self.assertEqual(res["error_type"], "file_not_found")

        lines = [line for line in stderr_buf.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 1)
        output = lines[0]
        self.assertIn("[ERROR]", output)
        self.assertIn("error_type=file_not_found", output)
        self.assertIn("operation=get_document_info", output)
        self.assertIn("filename=missing.docx", output)
        self.assertIn("recoverable=False", output)
        self.assertIn("missing.docx", output)
        self.assertNotIn("Traceback", stderr_buf.getvalue())

    def test_json_log_format_emits_single_line_json_to_stderr(self) -> None:
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_LOG_FORMAT"] = "json"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            ExceptionTool.handle_error(
                ValueError("invalid param"),
                filename="doc.docx",
                operation="add_paragraph",
            )

        self.assertEqual(stdout_buf.getvalue(), "")
        lines = [line for line in stderr_buf.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 1)
        record = json.loads(lines[0])
        self.assertEqual(record["level"], "ERROR")
        self.assertEqual(record["logger"], "word_mcp.exception.exception_tools")
        self.assertIn("timestamp", record)
        self.assertIn("error_type=validation", record["message"])
        self.assertIn("operation=add_paragraph", record["message"])
        self.assertIn("invalid param", record["message"])
        self.assertNotIn("exception", record)

    def test_json_log_format_includes_exception_in_dev_mode(self) -> None:
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_LOG_FORMAT"] = "  JSON  "
        os.environ["WORD_MCP_DEV_MODE"] = "true"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            try:
                raise RuntimeError("dev failure")
            except RuntimeError as exc:
                ExceptionTool.handle_error(exc, operation="dev_op")

        self.assertEqual(stdout_buf.getvalue(), "")
        lines = [line for line in stderr_buf.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 1)
        record = json.loads(lines[0])
        self.assertEqual(record["level"], "ERROR")
        self.assertIn("Traceback (most recent call last):", record["exception"])
        self.assertIn("RuntimeError: dev failure", record["exception"])

    def test_invalid_log_format_raises_value_error(self) -> None:
        from word_mcp.utils.logging_config import configure_logging, resolve_log_format

        os.environ["WORD_MCP_LOG_FORMAT"] = "xml"
        with self.assertRaises(ValueError):
            resolve_log_format()
        with self.assertRaises(ValueError):
            configure_logging()

    def test_tool_boundary_logs_warning_on_tool_error_sync_and_async(self) -> None:
        from fastmcp.exceptions import ToolError

        from word_mcp.utils.logging_config import configure_logging
        from word_mcp.validation.document_validators import tool_boundary

        @tool_boundary({}, operation="sync_boundary_op")
        def sync_failing_tool() -> dict[str, str]:
            raise ToolError("sync rejected")

        @tool_boundary({}, operation="async_boundary_op")
        async def async_failing_tool() -> dict[str, str]:
            raise ToolError("async rejected")

        @tool_boundary({}, operation="handled_error_op")
        def handled_failing_tool() -> dict[str, str]:
            raise ValueError("bad value")

        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            with self.assertRaises(ToolError):
                sync_failing_tool()
            with self.assertRaises(ToolError):
                asyncio.run(async_failing_tool())
            res = handled_failing_tool()

        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertEqual(res["status"], "error")
        lines = [line for line in stderr_buf.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 3)
        self.assertIn("[WARNING]", lines[0])
        self.assertIn("sync_boundary_op", lines[0])
        self.assertIn("sync rejected", lines[0])
        self.assertIn("[WARNING]", lines[1])
        self.assertIn("async_boundary_op", lines[1])
        self.assertIn("async rejected", lines[1])
        self.assertIn("[ERROR]", lines[2])
        self.assertIn("handled_error_op", lines[2])
        self.assertIn("bad value", lines[2])

    def test_compound_dispatch_logs_warning_on_invalid_action(self) -> None:
        from fastmcp.exceptions import ToolError

        from word_mcp.tools.compound_tools import _DOCUMENT_ACTIONS, _dispatch
        from word_mcp.utils.logging_config import configure_logging

        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            with self.assertRaises(ToolError):
                asyncio.run(
                    _dispatch("word_document", _DOCUMENT_ACTIONS, "nonexistent", {})
                )
            with self.assertRaises(ToolError):
                asyncio.run(_dispatch("word_document", _DOCUMENT_ACTIONS, "info", {}))

        self.assertEqual(stdout_buf.getvalue(), "")
        lines = [line for line in stderr_buf.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 2)
        self.assertIn("[WARNING]", lines[0])
        self.assertIn("group=word_document", lines[0])
        self.assertIn("action=nonexistent", lines[0])
        self.assertIn("Unknown action 'nonexistent'", lines[0])
        self.assertIn("[WARNING]", lines[1])
        self.assertIn("group=word_document", lines[1])
        self.assertIn("action=info", lines[1])
        self.assertIn("missing required parameter", lines[1])


if __name__ == "__main__":
    unittest.main()
