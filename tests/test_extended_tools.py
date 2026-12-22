"""Tests for the extended document tools in document_tools."""

import subprocess
from collections.abc import Generator
from pathlib import Path
from typing import Any
from unittest.mock import patch

import pytest
from docx import Document

from word_mcp.core.document import (
    _WINDOWS_WORD_POWERSHELL_SCRIPT,
    PDF_CONVERSION_TIMEOUT_SECONDS,
    _libreoffice_candidates,
)
from word_mcp.server import create_server
from word_mcp.tools import document_tools


@pytest.fixture  # type: ignore[misc]
def temp_docx_file(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("This is the first paragraph.")
    doc.add_paragraph("This is the second paragraph with the word Test.")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio  # type: ignore[misc]
async def test_get_paragraph_text_from_document(temp_docx_file: str) -> None:
    """Test getting text from a specific paragraph."""
    result = await document_tools.get_paragraph_text_from_document(temp_docx_file, 1)
    assert result["status"] == "success"
    assert "second paragraph" in result["paragraph"]["text"]


@pytest.mark.asyncio  # type: ignore[misc]
async def test_find_text_in_document(temp_docx_file: str) -> None:
    """Test finding text in a document."""
    result = await document_tools.find_text_in_document(temp_docx_file, "Test")
    assert result["status"] == "success"


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize("system", ["Linux", "Darwin", "Windows"])
async def test_convert_to_pdf_prioritizes_libreoffice_across_platforms(
    system: str,
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """LibreOffice headless is tried first on Linux, macOS, and Windows with atomic staging."""
    output_file = tmp_path / "output.pdf"
    invocations: list[tuple[list[str], dict[str, Any]]] = []

    def fake_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        invocations.append((cmd, kwargs))
        outdir_idx = cmd.index("--outdir") + 1
        staging_dir = Path(cmd[outdir_idx])
        assert staging_dir.parent == output_file.parent
        staged_pdf = staging_dir / (Path(temp_docx_file).stem + ".pdf")
        staged_pdf.write_bytes(b"%PDF-1.4\n%test\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    with (
        patch("platform.system", return_value=system),
        patch("subprocess.run", side_effect=fake_run),
    ):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert result["status"] == "success"
    assert result["pdf_path"] == str(output_file)
    assert "successfully converted" in result["message"]
    assert output_file.read_bytes().startswith(b"%PDF-1.4")
    assert len(invocations) == 1

    cmd, kwargs = invocations[0]
    assert cmd[0] == _libreoffice_candidates(system)[0]
    assert "--headless" in cmd
    assert kwargs["capture_output"] is True
    assert kwargs["shell"] is False
    assert kwargs["timeout"] == PDF_CONVERSION_TIMEOUT_SECONDS
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_linux_missing_libreoffice_returns_configuration_error(
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Linux stops after LibreOffice is missing and returns ConfigurationError without Word fallbacks."""
    output_file = tmp_path / "linux_missing.pdf"
    attempted_bins: list[str] = []

    def fake_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        attempted_bins.append(cmd[0])
        raise FileNotFoundError(f"{cmd[0]} not found")

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=fake_run),
    ):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert attempted_bins == ["libreoffice", "soffice"]
    assert result["status"] == "error"
    assert result["error_type"] == "configuration"
    assert result["recoverable"] is False
    assert "LibreOffice" in result["message"]
    assert "apt install libreoffice" in result["suggestion"]
    assert not output_file.exists()
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_linux_libreoffice_failure_returns_processing_error(
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Linux returns DocumentProcessingError when LibreOffice is installed but fails."""
    output_file = tmp_path / "linux_fail.pdf"

    def fake_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        raise subprocess.CalledProcessError(1, cmd, stderr="corrupt input")

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=fake_run),
    ):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert result["recoverable"] is True
    assert "corrupt input" in result["message"]
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_macos_falls_back_to_isolated_osascript(
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """macOS falls back to osascript subprocess with list args, capture_output, timeout, and atomic staging."""
    output_file = tmp_path / "macos_fallback.pdf"
    calls: list[tuple[list[str], dict[str, Any]]] = []

    def fake_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        calls.append((cmd, kwargs))
        if cmd[0] != "osascript":
            raise FileNotFoundError(f"{cmd[0]} not found")
        staged_pdf = Path(cmd[-1])
        assert staged_pdf.parent.parent == output_file.parent
        staged_pdf.write_bytes(b"%PDF-1.4\n%macos\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="ok", stderr="")

    with (
        patch("platform.system", return_value="Darwin"),
        patch("subprocess.run", side_effect=fake_run),
    ):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert result["status"] == "success"
    assert output_file.read_bytes().startswith(b"%PDF-1.4")

    lo_candidates = _libreoffice_candidates("Darwin")
    assert [c[0][0] for c in calls[:-1]] == lo_candidates
    assert "/Applications/LibreOffice.app/Contents/MacOS/soffice" in lo_candidates

    osa_cmd, osa_kwargs = calls[-1]
    assert osa_cmd[0] == "osascript"
    assert osa_cmd[1] == "-e"
    assert osa_cmd[3] == "--"
    assert osa_cmd[4] == temp_docx_file
    assert osa_kwargs["capture_output"] is True
    assert osa_kwargs["shell"] is False
    assert osa_kwargs["timeout"] == PDF_CONVERSION_TIMEOUT_SECONDS
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_macos_fallback_errors_do_not_corrupt_stdout(
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """macOS fallback returns structured ConfigurationError or DocumentProcessingError with clean stdout."""
    output_file = tmp_path / "macos_err.pdf"

    def missing_word_run(
        cmd: list[str], **kwargs: Any
    ) -> subprocess.CompletedProcess[str]:
        if cmd[0] != "osascript":
            raise FileNotFoundError(cmd[0])
        raise subprocess.CalledProcessError(
            1,
            cmd,
            stderr='execution error: Can\'t get application "Microsoft Word". (-1728)',
        )

    with (
        patch("platform.system", return_value="Darwin"),
        patch("subprocess.run", side_effect=missing_word_run),
    ):
        missing_res = await document_tools.convert_to_pdf(
            temp_docx_file, str(output_file)
        )

    assert missing_res["status"] == "error"
    assert missing_res["error_type"] == "configuration"
    assert capsys.readouterr().out == ""

    def timeout_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        if cmd[0] != "osascript":
            raise FileNotFoundError(cmd[0])
        raise subprocess.TimeoutExpired(cmd, PDF_CONVERSION_TIMEOUT_SECONDS)

    with (
        patch("platform.system", return_value="Darwin"),
        patch("subprocess.run", side_effect=timeout_run),
    ):
        timeout_res = await document_tools.convert_to_pdf(
            temp_docx_file, str(output_file)
        )

    assert timeout_res["status"] == "error"
    assert timeout_res["error_type"] == "document_processing"
    assert "timed out" in timeout_res["message"]
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_windows_falls_back_to_isolated_powershell_com(
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Windows tries LibreOffice standard paths first, then falls back to PowerShell COM with try/finally cleanup."""
    output_file = tmp_path / "windows_fallback.pdf"
    calls: list[tuple[list[str], dict[str, Any]]] = []

    def fake_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        calls.append((cmd, kwargs))
        if cmd[0] != "powershell":
            raise FileNotFoundError(f"{cmd[0]} not found")
        staged_pdf = Path(kwargs["env"]["WORD_MCP_PDF_OUTPUT"])
        assert kwargs["env"]["WORD_MCP_PDF_INPUT"] == temp_docx_file
        assert staged_pdf.parent.parent == output_file.parent
        staged_pdf.write_bytes(b"%PDF-1.4\n%windows\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    with (
        patch("platform.system", return_value="Windows"),
        patch("subprocess.run", side_effect=fake_run),
    ):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert result["status"] == "success"
    assert output_file.read_bytes().startswith(b"%PDF-1.4")

    lo_candidates = _libreoffice_candidates("Windows")
    assert [c[0][0] for c in calls[:-1]] == lo_candidates
    assert any(c.endswith(r"LibreOffice\program\soffice.exe") for c in lo_candidates)

    ps_cmd, ps_kwargs = calls[-1]
    assert ps_cmd[0] == "powershell"
    assert "-NoProfile" in ps_cmd
    assert "-NonInteractive" in ps_cmd
    assert ps_kwargs["capture_output"] is True
    assert ps_kwargs["shell"] is False
    assert ps_kwargs["timeout"] == PDF_CONVERSION_TIMEOUT_SECONDS
    assert "try {" in _WINDOWS_WORD_POWERSHELL_SCRIPT
    assert "} finally {" in _WINDOWS_WORD_POWERSHELL_SCRIPT
    assert "$word.Quit($false)" in _WINDOWS_WORD_POWERSHELL_SCRIPT
    assert "ReleaseComObject($word)" in _WINDOWS_WORD_POWERSHELL_SCRIPT
    assert "ReleaseComObject($doc)" in _WINDOWS_WORD_POWERSHELL_SCRIPT
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_windows_fallback_errors_and_unsupported_platform(
    temp_docx_file: str,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Windows missing Word COM yields ConfigurationError; unsupported OS yields ConfigurationError."""
    output_file = tmp_path / "win_err.pdf"

    def missing_com_run(
        cmd: list[str], **kwargs: Any
    ) -> subprocess.CompletedProcess[str]:
        if cmd[0] != "powershell":
            raise FileNotFoundError(cmd[0])
        raise subprocess.CalledProcessError(
            1,
            cmd,
            stderr="New-Object : Retrieving the COM class factory for component failed: 80040154",
        )

    with (
        patch("platform.system", return_value="Windows"),
        patch("subprocess.run", side_effect=missing_com_run),
    ):
        win_res = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert win_res["status"] == "error"
    assert win_res["error_type"] == "configuration"
    assert capsys.readouterr().out == ""

    with patch("platform.system", return_value="FreeBSD"):
        unsupported_res = await document_tools.convert_to_pdf(
            temp_docx_file, str(output_file)
        )

    assert unsupported_res["status"] == "error"
    assert unsupported_res["error_type"] == "configuration"
    assert "Unsupported platform" in unsupported_res["message"]
    assert capsys.readouterr().out == ""


@pytest.mark.asyncio  # type: ignore[misc]
async def test_compound_word_document_to_pdf_action(
    temp_docx_file: str,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Compound dispatcher word_document(action='to_pdf') preserves the convert_to_pdf contract."""
    monkeypatch.setenv("WORD_MCP_TOOLS", "compound")
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    output_file = tmp_path / "compound_out.pdf"
    server = create_server()

    def fake_run(cmd: list[str], **kwargs: Any) -> subprocess.CompletedProcess[str]:
        outdir_idx = cmd.index("--outdir") + 1
        staged_pdf = Path(cmd[outdir_idx]) / (Path(temp_docx_file).stem + ".pdf")
        staged_pdf.write_bytes(b"%PDF-1.4\n%compound\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.run", side_effect=fake_run),
    ):
        raw_result = await server.call_tool(
            "word_document",
            {
                "action": "to_pdf",
                "params": {
                    "filename": temp_docx_file,
                    "output_filename": str(output_file),
                },
            },
        )

    payload = (
        raw_result.structured_content
        if hasattr(raw_result, "structured_content")
        and raw_result.structured_content is not None
        else raw_result
    )
    assert isinstance(payload, dict)
    assert payload["status"] == "success"
    assert payload["pdf_path"] == str(output_file)
    assert output_file.is_file()
