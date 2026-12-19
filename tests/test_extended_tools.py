"""Tests for the extended document tools in document_tools."""

import os
import subprocess
import sys
from collections.abc import Generator
from pathlib import Path
from typing import Any
from unittest.mock import patch
from urllib.parse import urlparse
from urllib.request import url2pathname

import pytest
from docx import Document

from word_mcp.core.document import (
    _DOCX2PDF_MISSING_EXIT_CODE,
    _DOCX2PDF_MISSING_MARKER,
    _get_libreoffice_commands,
    core_convert_to_pdf,
)
from word_mcp.exception import ConfigurationError, DocumentProcessingError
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


def _install_fake_docx2pdf(
    monkeypatch: pytest.MonkeyPatch, module_dir: Path, source: str
) -> None:
    """Place a fake docx2pdf module on PYTHONPATH for child subprocess tests."""
    module_dir.mkdir(parents=True, exist_ok=True)
    (module_dir / "docx2pdf.py").write_text(source, encoding="utf-8")
    existing = os.environ.get("PYTHONPATH", "")
    new_path = f"{module_dir}{os.pathsep}{existing}" if existing else str(module_dir)
    monkeypatch.setenv("PYTHONPATH", new_path)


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
async def test_convert_to_pdf_windows(
    temp_docx_file: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test converting a document to PDF on Windows via isolated docx2pdf subprocess."""
    _install_fake_docx2pdf(
        monkeypatch,
        tmp_path / "_fake_pkgs",
        (
            "from pathlib import Path\n"
            "def convert(src, dst):\n"
            "    assert src.endswith('.docx')\n"
            "    assert dst.endswith('.pdf')\n"
            "    Path(dst).write_bytes(b'%PDF-1.4\\nwindows')\n"
        ),
    )
    output_file = tmp_path / "output.pdf"
    with patch("platform.system", return_value="Windows"):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert result["status"] == "success"
    assert "successfully converted" in result["message"]
    assert result["pdf_path"] == str(output_file)
    assert output_file.read_bytes() == b"%PDF-1.4\nwindows"


def test_convert_to_pdf_isolates_docx2pdf_stdout_and_system_exit(
    temp_docx_file: str,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """A docx2pdf print() + sys.exit(1) must not leak to stdout or terminate the server."""
    _install_fake_docx2pdf(
        monkeypatch,
        tmp_path / "_fake_pkgs",
        (
            "import sys\n"
            "def convert(src, dst):\n"
            "    print('JXA_STDOUT_LEAK_PAYLOAD')\n"
            "    sys.exit(1)\n"
        ),
    )
    output_file = tmp_path / "out.pdf"
    real_run = subprocess.run

    def fake_run(cmd: list[str], *args: Any, **kwargs: Any) -> Any:
        if cmd[0] != sys.executable:
            raise FileNotFoundError(f"No such file: {cmd[0]}")
        return real_run(cmd, *args, **kwargs)

    with (
        patch("platform.system", return_value="Darwin"),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
        pytest.raises(DocumentProcessingError) as exc_info,
    ):
        core_convert_to_pdf(temp_docx_file, str(output_file))

    captured = capsys.readouterr()
    assert captured.out == ""
    assert "JXA_STDOUT_LEAK_PAYLOAD" in str(exc_info.value)
    assert not output_file.exists()


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_uppercase_extensions_staged_to_lowercase(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Uppercase .DOCX and .PDF paths are staged as lowercase for docx2pdf and saved at requested path."""
    src_file = tmp_path / "INFORME.DOCX"
    doc = Document()
    doc.add_paragraph("Uppercase extension content.")
    doc.save(src_file)
    dst_file = tmp_path / "SALIDA.PDF"

    _install_fake_docx2pdf(
        monkeypatch,
        tmp_path / "_fake_pkgs",
        (
            "from pathlib import Path\n"
            "def convert(src, dst):\n"
            "    assert src.endswith('.docx'), f'expected lowercase .docx, got {src}'\n"
            "    assert dst.endswith('.pdf'), f'expected lowercase .pdf, got {dst}'\n"
            "    assert Path(src).is_file()\n"
            "    Path(dst).write_bytes(b'%PDF-1.4\\nuppercase-ok')\n"
        ),
    )

    with patch("platform.system", return_value="Windows"):
        result = await document_tools.convert_to_pdf(str(src_file), str(dst_file))

    assert result["status"] == "success"
    assert result["pdf_path"] == str(dst_file)
    assert dst_file.read_bytes() == b"%PDF-1.4\nuppercase-ok"
    leftovers = [p for p in tmp_path.iterdir() if p.name.startswith(".word_mcp_pdf_")]
    assert leftovers == []


@pytest.mark.parametrize("failure_mode", ["missing", "runtime_error"])
def test_convert_to_pdf_windows_falls_back_to_libreoffice(
    failure_mode: str, temp_docx_file: str, tmp_path: Path
) -> None:
    """On Windows, missing or failing docx2pdf must fall back to LibreOffice."""
    output_file = tmp_path / "fallback.pdf"
    calls: list[list[str]] = []

    def fake_run(cmd: list[str], *args: Any, **kwargs: Any) -> Any:
        calls.append(cmd)
        assert kwargs.get("stdin") is subprocess.DEVNULL
        if cmd[0] == sys.executable:
            if failure_mode == "missing":
                return subprocess.CompletedProcess(
                    cmd,
                    _DOCX2PDF_MISSING_EXIT_CODE,
                    stdout="",
                    stderr=f"{_DOCX2PDF_MISSING_MARKER} No module named 'docx2pdf'\n",
                )
            return subprocess.CompletedProcess(
                cmd, 1, stdout="COM error", stderr="Word unavailable"
            )

        outdir = cmd[cmd.index("--outdir") + 1]
        pdf_name = Path(temp_docx_file).stem + ".pdf"
        (Path(outdir) / pdf_name).write_bytes(b"%PDF-1.4\nlibreoffice-win")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    with (
        patch("platform.system", return_value="Windows"),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
    ):
        result_path = core_convert_to_pdf(temp_docx_file, str(output_file))

    assert result_path == str(output_file)
    assert output_file.read_bytes() == b"%PDF-1.4\nlibreoffice-win"
    assert len(calls) == 2
    assert calls[0][0] == sys.executable
    assert calls[1][0] == "soffice"


def test_get_libreoffice_commands_windows_includes_standard_paths(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Windows LibreOffice discovery includes PATH binaries and standard install paths."""
    monkeypatch.setenv("PROGRAMFILES", r"C:\Program Files")
    monkeypatch.setenv("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
    commands = _get_libreoffice_commands("Windows")

    assert commands[0] == "soffice"
    assert commands[1] == "soffice.exe"
    assert r"C:\Program Files\LibreOffice\program\soffice.exe" in commands
    assert r"C:\Program Files (x86)\LibreOffice\program\soffice.exe" in commands


@pytest.mark.parametrize("system", ["Linux", "Darwin", "Windows"])
def test_libreoffice_uses_isolated_user_installation_profile_and_cleans_up(
    system: str, temp_docx_file: str, tmp_path: Path
) -> None:
    """Every LibreOffice call passes -env:UserInstallation=file://... and cleans it up."""
    seen_profile_dirs: list[Path] = []
    seen_uris: list[str] = []

    def fake_run(cmd: list[str], *args: Any, **kwargs: Any) -> Any:
        assert kwargs.get("stdin") is subprocess.DEVNULL
        assert kwargs.get("capture_output") is True
        assert kwargs.get("text") is True

        if cmd[0] == sys.executable:
            return subprocess.CompletedProcess(
                cmd,
                _DOCX2PDF_MISSING_EXIT_CODE,
                stdout="",
                stderr=f"{_DOCX2PDF_MISSING_MARKER} missing\n",
            )

        assert "--headless" in cmd
        assert "--norestore" in cmd
        assert "--nolockcheck" in cmd
        user_install_args = [
            arg for arg in cmd if arg.startswith("-env:UserInstallation=")
        ]
        assert len(user_install_args) == 1
        uri = user_install_args[0].split("=", 1)[1]
        assert uri.startswith("file://")
        parsed = urlparse(uri)
        profile_path = Path(url2pathname(parsed.path))
        assert profile_path.is_dir()
        assert tmp_path in profile_path.parents
        seen_profile_dirs.append(profile_path)
        seen_uris.append(uri)

        outdir = cmd[cmd.index("--outdir") + 1]
        pdf_name = Path(temp_docx_file).stem + ".pdf"
        (Path(outdir) / pdf_name).write_bytes(b"%PDF-1.4\nisolated")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    with (
        patch("platform.system", return_value=system),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
    ):
        out1 = tmp_path / "first.pdf"
        out2 = tmp_path / "second.pdf"
        core_convert_to_pdf(temp_docx_file, str(out1))
        core_convert_to_pdf(temp_docx_file, str(out2))

    assert len(seen_profile_dirs) == 2
    assert seen_uris[0] != seen_uris[1]
    for profile_dir in seen_profile_dirs:
        assert not profile_dir.exists()


def test_convert_to_pdf_macos_tries_libreoffice_then_docx2pdf(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """macOS tries LibreOffice first and falls back to isolated docx2pdf subprocess."""
    output_file = tmp_path / "macos.pdf"
    calls: list[list[str]] = []

    def fake_run(cmd: list[str], *args: Any, **kwargs: Any) -> Any:
        calls.append(cmd)
        if cmd[0] != sys.executable:
            raise FileNotFoundError(f"missing {cmd[0]}")
        staged_output = cmd[-1]
        Path(staged_output).write_bytes(b"%PDF-1.4\nmacos-docx2pdf")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    with (
        patch("platform.system", return_value="Darwin"),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
    ):
        result_path = core_convert_to_pdf(temp_docx_file, str(output_file))

    assert result_path == str(output_file)
    assert output_file.read_bytes() == b"%PDF-1.4\nmacos-docx2pdf"
    assert calls[0][0] == "soffice"
    assert calls[-1][0] == sys.executable


def test_convert_to_pdf_linux_never_invokes_docx2pdf_and_reports_libreoffice_only(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """On Linux, missing LibreOffice raises ConfigurationError without mentioning Word."""
    output_file = tmp_path / "linux.pdf"
    calls: list[list[str]] = []

    def fake_run(cmd: list[str], *args: Any, **kwargs: Any) -> Any:
        calls.append(cmd)
        raise FileNotFoundError(f"missing {cmd[0]}")

    with (
        patch("platform.system", return_value="Linux"),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
        pytest.raises(ConfigurationError) as exc_info,
    ):
        core_convert_to_pdf(temp_docx_file, str(output_file))

    assert all(cmd[0] != sys.executable for cmd in calls)
    error_text = f"{exc_info.value} {exc_info.value.suggestion or ''}".lower()
    assert "libreoffice" in error_text
    assert "microsoft word" not in error_text
    assert "docx2pdf" not in error_text


def test_convert_to_pdf_docx2pdf_timeout_raises_processing_error(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """A docx2pdf subprocess timeout is caught and surfaces as DocumentProcessingError."""
    output_file = tmp_path / "timeout.pdf"

    def fake_run(cmd: list[str], *args: Any, **kwargs: Any) -> Any:
        if cmd[0] == sys.executable:
            raise subprocess.TimeoutExpired(cmd=cmd, timeout=kwargs["timeout"])
        raise FileNotFoundError(f"missing {cmd[0]}")

    with (
        patch("platform.system", return_value="Windows"),
        patch("word_mcp.core.document.subprocess.run", side_effect=fake_run),
        pytest.raises(DocumentProcessingError, match="timed out"),
    ):
        core_convert_to_pdf(temp_docx_file, str(output_file), timeout=5.0)
