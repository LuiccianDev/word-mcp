"""Tests for centralized startup environment configuration validation."""

from __future__ import annotations

import io
import json
import logging
import os
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from typing import Any
from unittest.mock import patch

import pytest

from word_mcp.config import (
    load_server_config,
    parse_allowed_directories,
    resolve_allowed_directories,
    resolve_dev_mode,
    resolve_tool_mode,
)
from word_mcp.exception import ConfigurationError
from word_mcp.server import create_server
from word_mcp.tools.document_tools import list_available_documents
from word_mcp.tools.register_tools import get_tool_mode
from word_mcp.utils.logging_config import (
    configure_logging,
    is_dev_mode,
    resolve_log_level,
)
from word_mcp.utils.security import get_allowed_directories


def _clear_config_env(monkeypatch: pytest.MonkeyPatch) -> None:
    for key in (
        "WORD_MCP_DIRS",
        "MCP_ALLOWED_DIRECTORIES",
        "WORD_MCP_TOOLS",
        "WORD_MCP_TOOL_MODE",
        "WORD_MCP_DEV_MODE",
        "WORD_MCP_LOG_LEVEL",
    ):
        monkeypatch.delenv(key, raising=False)


class TestAllowedDirectoriesParsing:
    """Verify WORD_MCP_DIRS parsing, fallbacks, comma safety, and validation."""

    def test_existing_directory_with_comma_is_not_split(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        comma_dir = tmp_path / "Acme, Inc"
        comma_dir.mkdir()
        monkeypatch.setenv("WORD_MCP_DIRS", str(comma_dir))

        assert get_allowed_directories() == [str(comma_dir.resolve())]
        config = load_server_config()
        assert config.allowed_dirs == (str(comma_dir.resolve()),)
        assert config.warnings == ()

    def test_json_array_preserves_commas_even_when_missing(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        dir_one = tmp_path / "Acme, Inc"
        dir_two = tmp_path / "Reports, 2026"
        monkeypatch.setenv("WORD_MCP_DIRS", json.dumps([str(dir_one), str(dir_two)]))

        allowed, warnings = resolve_allowed_directories()
        assert allowed == [str(dir_one.resolve()), str(dir_two.resolve())]
        assert len(warnings) == 2

    def test_native_pathsep_preserves_commas(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        dir_one = tmp_path / "Acme, Inc"
        dir_two = tmp_path / "Clients"
        dir_one.mkdir()
        dir_two.mkdir()
        monkeypatch.setenv("WORD_MCP_DIRS", f"{dir_one}{os.pathsep}{dir_two}")

        assert get_allowed_directories() == [
            str(dir_one.resolve()),
            str(dir_two.resolve()),
        ]

    def test_escaped_commas_preserve_folder_name(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        dir_one = tmp_path / "Acme, Inc"
        dir_two = tmp_path / "Shared"
        escaped_one = str(dir_one).replace(",", r"\,")
        monkeypatch.setenv("WORD_MCP_DIRS", f"{escaped_one},{dir_two}")

        assert get_allowed_directories() == [
            str(dir_one.resolve()),
            str(dir_two.resolve()),
        ]

    def test_classic_comma_separated_remains_supported(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        dir_a = tmp_path / "alpha"
        dir_b = tmp_path / "beta"
        dir_a.mkdir()
        dir_b.mkdir()
        monkeypatch.setenv("WORD_MCP_DIRS", f" {dir_a} , {dir_b} ")

        assert get_allowed_directories() == [
            str(dir_a.resolve()),
            str(dir_b.resolve()),
        ]

    def test_whitespace_only_word_mcp_dirs_uses_legacy_fallback_or_default(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        legacy_dir = tmp_path / "legacy_docs"
        legacy_dir.mkdir()
        monkeypatch.setenv("WORD_MCP_DIRS", "   ")
        monkeypatch.setenv("MCP_ALLOWED_DIRECTORIES", str(legacy_dir))
        assert get_allowed_directories() == [str(legacy_dir.resolve())]

        monkeypatch.setenv("MCP_ALLOWED_DIRECTORIES", "   ")
        default_dirs = get_allowed_directories()
        assert default_dirs == [str(Path("./documents").resolve())]

    @pytest.mark.parametrize(
        "bad_value",
        [
            " , , ",
            ",",
            "[]",
            '["", "   "]',
            f"{os.pathsep}{os.pathsep}",
        ],
    )
    def test_explicit_empty_entries_raise_configuration_error(
        self, monkeypatch: pytest.MonkeyPatch, bad_value: str
    ) -> None:
        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_DIRS", bad_value)
        with pytest.raises(ConfigurationError, match="zero valid directories"):
            create_server()

    @pytest.mark.parametrize(
        "bad_json",
        [
            '["/tmp/unterminated',
            "[123, 456]",
            '["/tmp/a", null]',
        ],
    )
    def test_invalid_json_array_raises_configuration_error(self, bad_json: str) -> None:
        with pytest.raises(ConfigurationError):
            parse_allowed_directories(bad_json)

    def test_regular_file_in_word_mcp_dirs_stops_create_server(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        regular_file = tmp_path / "report, final.docx"
        regular_file.write_text("not a directory", encoding="utf-8")
        monkeypatch.setenv("WORD_MCP_DIRS", str(regular_file))

        with pytest.raises(ConfigurationError, match="points to a file"):
            create_server()

    def test_nonexistent_directory_logs_warning_to_stderr_without_creating_it(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        missing_dir = tmp_path / "does_not_exist_yet"
        monkeypatch.setenv("WORD_MCP_DIRS", str(missing_dir))
        monkeypatch.setenv("WORD_MCP_LOG_LEVEL", "WARNING")

        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            create_server()

        assert stdout_buf.getvalue() == ""
        assert "does not exist yet" in stderr_buf.getvalue()
        assert str(missing_dir.resolve()) not in stderr_buf.getvalue()
        assert not missing_dir.exists()


class TestDevModeAndToolModeValidation:
    """Verify strict boolean validation and trim-before-fallback behavior."""

    @pytest.mark.parametrize("val", ["1", "true", "TRUE", " yes ", "On"])
    def test_valid_true_dev_mode_values(
        self, monkeypatch: pytest.MonkeyPatch, val: str
    ) -> None:
        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_DEV_MODE", val)
        assert resolve_dev_mode() is True
        assert is_dev_mode() is True

    @pytest.mark.parametrize("val", ["0", "false", "FALSE", " no ", "Off", "", "   "])
    def test_valid_false_dev_mode_values(
        self, monkeypatch: pytest.MonkeyPatch, val: str
    ) -> None:
        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_DEV_MODE", val)
        assert resolve_dev_mode() is False
        assert is_dev_mode() is False

    @pytest.mark.parametrize("typo", ["ture", "enabled", "2", "fals"])
    def test_invalid_dev_mode_fails_startup_listing_accepted_values(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path, typo: str
    ) -> None:
        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        monkeypatch.setenv("WORD_MCP_DEV_MODE", typo)

        with pytest.raises(ConfigurationError) as exc_info:
            create_server()

        msg = str(exc_info.value)
        assert "WORD_MCP_DEV_MODE" in msg
        for expected in ("1", "true", "yes", "on", "0", "false", "no", "off"):
            assert expected in msg

    def test_whitespace_word_mcp_tools_falls_back_to_legacy_or_compound(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_TOOLS", "   ")
        monkeypatch.setenv("WORD_MCP_TOOL_MODE", "full")
        assert resolve_tool_mode() == "full"
        assert get_tool_mode() == "full"

        monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
        assert resolve_tool_mode() == "compound"
        assert get_tool_mode() == "compound"

        monkeypatch.setenv("WORD_MCP_TOOL_MODE", "   ")
        assert resolve_tool_mode() == "compound"

    def test_whitespace_log_level_falls_back_to_dev_mode_default(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_LOG_LEVEL", "   ")
        monkeypatch.setenv("WORD_MCP_DEV_MODE", "true")
        assert resolve_log_level() == logging.DEBUG


class TestListAvailableDocumentsResilience:
    """Verify list_available_documents handles non-directories and OSError gracefully."""

    @pytest.mark.asyncio
    async def test_skips_regular_file_and_unreadable_dir_with_stderr_warnings(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        _clear_config_env(monkeypatch)
        valid_dir = tmp_path / "valid"
        valid_dir.mkdir()
        doc_file = valid_dir / "sample.docx"
        doc_file.write_bytes(b"placeholder")

        not_a_dir = tmp_path / "regular.txt"
        not_a_dir.write_text("file", encoding="utf-8")

        unreadable_dir = tmp_path / "unreadable"
        unreadable_dir.mkdir()

        monkeypatch.setenv("WORD_MCP_DIRS", f"{valid_dir}{os.pathsep}{unreadable_dir}")

        real_scandir = os.scandir

        def fake_scandir(path: str | os.PathLike[str]) -> Any:
            if Path(path).resolve() == unreadable_dir.resolve():
                raise PermissionError(13, "Permission denied", str(path))
            return real_scandir(path)

        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with (
            redirect_stdout(stdout_buf),
            redirect_stderr(stderr_buf),
            patch(
                "word_mcp.tools.document_tools._get_allowed_directories",
                return_value=[
                    str(not_a_dir.resolve()),
                    str(unreadable_dir.resolve()),
                    str(valid_dir.resolve()),
                ],
            ),
            patch("word_mcp.tools.document_tools.os.scandir", side_effect=fake_scandir),
        ):
            configure_logging("WARNING")
            result = await list_available_documents()

        assert stdout_buf.getvalue() == ""
        stderr_output = stderr_buf.getvalue()
        assert "Skipping non-directory path" in stderr_output
        assert "Unable to list documents in directory" in stderr_output

        assert result["status"] == "success"
        assert result["pagination"]["total"] == 1
        assert [d["name"] for d in result["documents"]] == ["sample.docx"]


class TestCliStartupErrors:
    """Verify CLI main() reports ConfigurationError cleanly on stderr only."""

    def test_main_exits_with_stderr_message_on_invalid_dev_mode(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        from word_mcp.__main__ import main

        _clear_config_env(monkeypatch)
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
        monkeypatch.setenv("WORD_MCP_DEV_MODE", "ture")
        monkeypatch.setattr("sys.argv", ["luiccian-word-mcp"])

        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            with pytest.raises(SystemExit) as exc_info:
                main()

        assert exc_info.value.code == 1
        assert stdout_buf.getvalue() == ""
        assert "WORD_MCP_DEV_MODE" in stderr_buf.getvalue()
