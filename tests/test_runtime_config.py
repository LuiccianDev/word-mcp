"""Behavioral tests for runtime logging and environment configuration."""

import io
import logging
import os
import unittest
import warnings
from contextlib import redirect_stderr, redirect_stdout


class TestRuntimeConfig(unittest.TestCase):
    """Verify LOG_LEVEL and DEV_MODE behavior and stderr-only logging."""

    def setUp(self) -> None:
        self._env_backup = os.environ.copy()
        for key in (
            "WORD_MCP_LOG_LEVEL",
            "WORD_MCP_DEV_MODE",
            "WORD_MCP_TOOLS",
            "WORD_MCP_TOOL_MODE",
            "WORD_MCP_DIRS",
            "MCP_ALLOWED_DIRECTORIES",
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

    def test_legacy_mcp_allowed_directories_emits_deprecation_and_log_warning(
        self,
    ) -> None:
        from word_mcp.utils.security import get_allowed_directories

        os.environ["MCP_ALLOWED_DIRECTORIES"] = "./documents"
        with (
            warnings.catch_warnings(record=True) as caught,
            self.assertLogs("word_mcp.utils.security", level="WARNING") as logs,
        ):
            warnings.simplefilter("always")
            dirs = get_allowed_directories()

        self.assertEqual(len(dirs), 1)
        self.assertTrue(
            any(
                issubclass(w.category, DeprecationWarning)
                and "MCP_ALLOWED_DIRECTORIES" in str(w.message)
                for w in caught
            )
        )
        self.assertTrue(any("MCP_ALLOWED_DIRECTORIES" in msg for msg in logs.output))

    def test_legacy_tool_mode_env_var_emits_deprecation_and_log_warning(self) -> None:
        from word_mcp.tools.register_tools import get_tool_mode

        os.environ["WORD_MCP_TOOL_MODE"] = "full"
        with (
            warnings.catch_warnings(record=True) as caught,
            self.assertLogs("word_mcp.tools.register_tools", level="WARNING") as logs,
        ):
            warnings.simplefilter("always")
            mode = get_tool_mode()

        self.assertEqual(mode, "full")
        self.assertTrue(
            any(
                issubclass(w.category, DeprecationWarning)
                and "WORD_MCP_TOOL_MODE" in str(w.message)
                for w in caught
            )
        )
        self.assertTrue(any("WORD_MCP_TOOL_MODE" in msg for msg in logs.output))

    def test_granular_alias_emits_deprecation_and_log_warning(self) -> None:
        from word_mcp.tools.register_tools import get_tool_mode

        os.environ["WORD_MCP_TOOLS"] = "granular"
        with (
            warnings.catch_warnings(record=True) as caught,
            self.assertLogs("word_mcp.tools.register_tools", level="WARNING") as logs,
        ):
            warnings.simplefilter("always")
            mode = get_tool_mode()

        self.assertEqual(mode, "full")
        self.assertTrue(
            any(
                issubclass(w.category, DeprecationWarning)
                and "granular" in str(w.message)
                for w in caught
            )
        )
        self.assertTrue(any("granular" in msg for msg in logs.output))


if __name__ == "__main__":
    unittest.main()
