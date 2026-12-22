"""Behavioral tests for runtime logging and environment configuration."""

import io
import logging
import os
import unittest
from contextlib import redirect_stderr, redirect_stdout


class TestRuntimeConfig(unittest.TestCase):
    """Verify LOG_LEVEL and DEV_MODE behavior and stderr-only logging."""

    def setUp(self) -> None:
        self._env_backup = os.environ.copy()
        for key in ("WORD_MCP_LOG_LEVEL", "WORD_MCP_DEV_MODE", "WORD_MCP_TOOLS"):
            os.environ.pop(key, None)
        logger = logging.getLogger("word_mcp")
        self._orig_handlers = logger.handlers[:]
        self._orig_level = logger.level
        self._orig_propagate = logger.propagate
        root_logger = logging.getLogger()
        self._orig_root_handlers = root_logger.handlers[:]
        self._orig_root_level = root_logger.level

    def tearDown(self) -> None:
        os.environ.clear()
        os.environ.update(self._env_backup)
        logger = logging.getLogger("word_mcp")
        logger.handlers[:] = self._orig_handlers
        logger.setLevel(self._orig_level)
        logger.propagate = self._orig_propagate
        root_logger = logging.getLogger()
        root_logger.handlers[:] = self._orig_root_handlers
        root_logger.setLevel(self._orig_root_level)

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

    def test_exception_tool_logs_structured_error_to_stderr_in_production_mode(
        self,
    ) -> None:
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_DEV_MODE"] = "false"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            res = ExceptionTool.handle_error(
                ValueError("invalid paragraph index"),
                filename="report.docx",
                operation="add_paragraph",
            )

        output = stderr_buf.getvalue()
        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertEqual(res["status"], "error")
        self.assertEqual(res["error_type"], "validation")
        self.assertIn("error_type=validation", output)
        self.assertIn("operation=add_paragraph", output)
        self.assertIn("recoverable=False", output)
        self.assertIn("invalid paragraph index", output)
        self.assertNotIn("Traceback (most recent call last):", output)

    def test_exception_tool_logs_traceback_for_unknown_error_in_production_mode(
        self,
    ) -> None:
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_DEV_MODE"] = "false"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            try:
                raise RuntimeError("unexpected internal crash")
            except RuntimeError as exc:
                res = ExceptionTool.handle_error(exc, operation="build_document")

        output = stderr_buf.getvalue()
        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertEqual(res["error_type"], "unknown")
        self.assertIs(res["recoverable"], False)
        self.assertTrue(res.get("suggestion"))
        self.assertIn("error_type=unknown", output)
        self.assertIn("operation=build_document", output)
        self.assertIn("Traceback (most recent call last):", output)
        self.assertIn("RuntimeError: unexpected internal crash", output)

    def test_exception_tool_sanitizes_secrets_and_long_content_in_stderr(
        self,
    ) -> None:
        from word_mcp.exception import ValidationError
        from word_mcp.exception.exception_tools import ExceptionTool
        from word_mcp.utils.logging_config import configure_logging

        os.environ["WORD_MCP_DEV_MODE"] = "false"
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        long_secret_msg = (
            "Failed auth password=SuperSecret99! token='tok_xyz_123'\n"
            + "SENSITIVE_BODY " * 60
        )
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            configure_logging()
            ExceptionTool.handle_error(
                ValidationError(long_secret_msg),
                operation="unprotect_document",
            )

        output = stderr_buf.getvalue()
        self.assertEqual(stdout_buf.getvalue(), "")
        self.assertNotIn("SuperSecret99!", output)
        self.assertNotIn("tok_xyz_123", output)
        self.assertIn("password=[REDACTED]", output)
        self.assertIn("token=[REDACTED]", output)
        self.assertIn("...[truncated]", output)
        self.assertEqual(len(output.strip().splitlines()), 1)


if __name__ == "__main__":
    unittest.main()
