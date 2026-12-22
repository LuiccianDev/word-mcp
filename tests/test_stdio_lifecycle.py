"""End-to-end stdio lifecycle, signal shutdown, and stdout isolation tests."""

from __future__ import annotations

import io
import json
import logging
import os
import signal
import subprocess
import sys
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch

import pytest
from docx import Document

from word_mcp.core.document import core_convert_to_pdf
from word_mcp.utils.logging_config import _WordMcpStderrHandler, configure_logging


_INITIALIZE_REQUEST = (
    json.dumps(
        {
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2024-11-05",
                "capabilities": {},
                "clientInfo": {"name": "word-mcp-test", "version": "1.0.0"},
            },
        }
    )
    + "\n"
)


def _base_env(**overrides: str) -> dict[str, str]:
    env = os.environ.copy()
    for key in (
        "WORD_MCP_LOG_LEVEL",
        "WORD_MCP_DEV_MODE",
        "WORD_MCP_TOOLS",
        "WORD_MCP_TOOL_MODE",
    ):
        env.pop(key, None)
    env.update(overrides)
    return env


def test_stdio_subprocess_initialize_framing_and_clean_eof_shutdown() -> None:
    """Subprocess emits only valid JSON-RPC on stdout and logs lifecycle on stderr."""
    proc = subprocess.Popen(
        [sys.executable, "-m", "word_mcp"],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        env=_base_env(WORD_MCP_LOG_LEVEL="INFO"),
    )
    assert proc.stdin is not None
    assert proc.stdout is not None
    assert proc.stderr is not None

    stdout_data, stderr_data = proc.communicate(_INITIALIZE_REQUEST, timeout=20)

    assert proc.returncode == 0, (
        f"Unexpected exit code {proc.returncode}: {stderr_data}"
    )
    stdout_lines = [line for line in stdout_data.splitlines() if line.strip()]
    assert len(stdout_lines) >= 1, (
        f"Expected JSON-RPC response on stdout; stderr={stderr_data}"
    )

    parsed_messages = [json.loads(line) for line in stdout_lines]
    init_responses = [msg for msg in parsed_messages if msg.get("id") == 1]
    assert len(init_responses) == 1
    assert init_responses[0]["jsonrpc"] == "2.0"
    assert "result" in init_responses[0]
    assert init_responses[0]["result"]["serverInfo"]["name"] == "word_mcp"

    assert "Starting Word MCP Server" in stderr_data
    assert "lifespan started" in stderr_data
    assert "shutting down" in stderr_data
    assert "Traceback (most recent call last):" not in stderr_data


@pytest.mark.parametrize("module_name", ["word_mcp", "word_mcp.server"])
@pytest.mark.parametrize(
    ("env_key", "env_value"),
    [
        ("WORD_MCP_LOG_LEVEL", "INVALID_LEVEL"),
        ("WORD_MCP_TOOLS", "invalid_mode"),
    ],
)
def test_stdio_subprocess_invalid_config_exits_cleanly(
    module_name: str, env_key: str, env_value: str
) -> None:
    """Invalid startup config exits with code 2, empty stdout, and concise stderr."""
    result = subprocess.run(
        [sys.executable, "-m", module_name],
        input="",
        capture_output=True,
        text=True,
        timeout=45,
        env=_base_env(**{env_key: env_value}),
    )

    assert result.returncode in (1, 2)
    assert result.stdout == ""
    assert env_key in result.stderr
    assert "Traceback (most recent call last):" not in result.stderr


@pytest.mark.skipif(os.name == "nt", reason="POSIX signal semantics test")
@pytest.mark.parametrize("sig", [signal.SIGTERM, signal.SIGINT])
def test_stdio_subprocess_signal_shutdown_is_clean(sig: signal.Signals) -> None:
    """Sending SIGTERM or SIGINT triggers clean lifespan teardown without traceback."""
    proc = subprocess.Popen(
        [sys.executable, "-m", "word_mcp"],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        env=_base_env(WORD_MCP_LOG_LEVEL="INFO"),
    )
    assert proc.stdin is not None
    assert proc.stdout is not None
    assert proc.stderr is not None

    try:
        proc.stdin.write(_INITIALIZE_REQUEST)
        proc.stdin.flush()

        # Wait until initialize response arrives so lifespan is guaranteed active.
        response_line = proc.stdout.readline()
        assert response_line, "Server exited before returning initialize response"
        response = json.loads(response_line)
        assert response["id"] == 1
        assert "result" in response

        proc.send_signal(sig)
        remaining_stdout, stderr_data = proc.communicate(timeout=15)
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait(timeout=5)

    assert proc.returncode == 0, (
        f"Signal {sig.name} exit={proc.returncode}, stderr={stderr_data}"
    )
    assert remaining_stdout == ""
    assert "lifespan started" in stderr_data
    assert "shutting down" in stderr_data
    assert "Traceback (most recent call last):" not in stderr_data


def test_configure_logging_routes_third_party_root_logs_to_stderr_without_duplicates(
    caplog: pytest.LogCaptureFixture,
) -> None:
    """Root logger routes third-party records to stderr while preserving pytest caplog."""
    root_logger = logging.getLogger()
    orig_handlers = root_logger.handlers[:]
    orig_level = root_logger.level
    app_logger = logging.getLogger("word_mcp")
    orig_app_handlers = app_logger.handlers[:]
    orig_app_level = app_logger.level
    orig_app_propagate = app_logger.propagate

    try:
        stdout_buf = io.StringIO()
        stderr_buf = io.StringIO()
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            # Attach a stray stdout StreamHandler to verify it gets redirected.
            stray_stdout_handler = logging.StreamHandler(sys.stdout)
            root_logger.addHandler(stray_stdout_handler)

            configure_logging("INFO")
            configure_logging("INFO")

            with caplog.at_level(logging.INFO, logger="third_party.sample"):
                logging.getLogger("third_party.sample").info("third party hello")

        assert stdout_buf.getvalue() == ""
        assert "third party hello" in stderr_buf.getvalue()
        assert "third party hello" in caplog.text
        managed_handlers = [
            h for h in root_logger.handlers if isinstance(h, _WordMcpStderrHandler)
        ]
        assert len(managed_handlers) == 1
    finally:
        root_logger.handlers[:] = orig_handlers
        root_logger.setLevel(orig_level)
        app_logger.handlers[:] = orig_app_handlers
        app_logger.setLevel(orig_app_level)
        app_logger.propagate = orig_app_propagate


def test_core_convert_to_pdf_redirects_docx2pdf_stdout_windows(tmp_path: Path) -> None:
    """Windows native Word subprocess bridge writes zero bytes to MCP stdout."""
    docx_path = tmp_path / "sample.docx"
    pdf_path = tmp_path / "sample.pdf"
    doc = Document()
    doc.add_paragraph("Hello PDF")
    doc.save(docx_path)

    def _fake_run(cmd: list[str], **kwargs: object) -> subprocess.CompletedProcess[str]:
        env = kwargs.get("env")
        assert isinstance(env, dict)
        out_file = env.get("WORD_MCP_PDF_OUTPUT")
        assert isinstance(out_file, str)
        Path(out_file).write_bytes(b"%PDF-1.4\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="noisy", stderr="")

    stdout_buf = io.StringIO()
    stderr_buf = io.StringIO()
    with (
        patch("platform.system", return_value="Windows"),
        patch("word_mcp.core.document._libreoffice_candidates", return_value=[]),
        patch("subprocess.run", side_effect=_fake_run),
        redirect_stdout(stdout_buf),
        redirect_stderr(stderr_buf),
    ):
        result = core_convert_to_pdf(str(docx_path), str(pdf_path))

    assert result == str(pdf_path)
    assert stdout_buf.getvalue() == ""


def test_core_convert_to_pdf_redirects_docx2pdf_stdout_unix_fallback(
    tmp_path: Path,
) -> None:
    """Linux/macOS LibreOffice conversion writes zero bytes to MCP stdout."""
    docx_path = tmp_path / "sample_unix.docx"
    pdf_path = tmp_path / "sample_unix.pdf"
    doc = Document()
    doc.add_paragraph("Hello Unix PDF")
    doc.save(docx_path)

    def _fake_run(
        cmd: list[str], **_kwargs: object
    ) -> subprocess.CompletedProcess[str]:
        outdir_idx = cmd.index("--outdir") + 1
        staged_pdf = Path(cmd[outdir_idx]) / f"{docx_path.stem}.pdf"
        staged_pdf.write_bytes(b"%PDF-1.4\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="convert progress", stderr="")

    stdout_buf = io.StringIO()
    stderr_buf = io.StringIO()
    with (
        patch("platform.system", return_value="Linux"),
        patch(
            "word_mcp.core.document._libreoffice_candidates",
            return_value=["/usr/bin/soffice"],
        ),
        patch("subprocess.run", side_effect=_fake_run),
        redirect_stdout(stdout_buf),
        redirect_stderr(stderr_buf),
    ):
        result = core_convert_to_pdf(str(docx_path), str(pdf_path))

    assert result == str(pdf_path)
    assert stdout_buf.getvalue() == ""
