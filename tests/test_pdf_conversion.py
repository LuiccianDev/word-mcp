"""Unit and contract tests for PDF conversion (core_convert_to_pdf and convert_to_pdf)."""

from __future__ import annotations

import os
import platform
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest
from docx import Document

from word_mcp.core.document import core_convert_to_pdf
from word_mcp.exception import ConfigurationError, DocumentProcessingError
from word_mcp.tools import document_tools


def _create_sample_docx(path: Path) -> Path:
    """Create a minimal valid .docx file at the given path."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.add_paragraph("Sample document for PDF conversion testing.")
    doc.save(path)
    return path


def _make_fake_docx2pdf(
    side_effect: Any = None,
) -> tuple[SimpleNamespace, list[tuple[str, str]]]:
    """Build a fake docx2pdf module capturing convert(src, dst) calls."""
    calls: list[tuple[str, str]] = []

    def _convert(src: str, dst: str) -> None:
        calls.append((src, dst))
        if callable(side_effect):
            side_effect(src, dst)
        elif isinstance(side_effect, Exception):
            raise side_effect
        else:
            Path(dst).write_bytes(b"%PDF-1.4 fake docx2pdf output")

    return SimpleNamespace(convert=_convert), calls


def _make_libreoffice_runner(
    *,
    succeed_on_cmd: str | None = None,
    fail_with: dict[str, Exception | str] | None = None,
    pdf_bytes: bytes = b"%PDF-1.4 fake libreoffice output",
) -> tuple[Any, list[dict[str, Any]]]:
    """Return a mock subprocess.run callable and recorded invocation list.

    ``fail_with`` maps a command name (or ``"*"``) to an exception instance or
    ``"no_output"`` (to simulate a zero exit code without creating a PDF).
    """
    recorded: list[dict[str, Any]] = []
    failures = fail_with or {}

    def _fake_run(
        cmd: list[str],
        *,
        capture_output: bool = False,
        text: bool = False,
        timeout: int | None = None,
        check: bool = False,
    ) -> subprocess.CompletedProcess[str]:
        recorded.append(
            {
                "cmd": list(cmd),
                "capture_output": capture_output,
                "text": text,
                "timeout": timeout,
                "check": check,
            }
        )
        cmd_name = cmd[0]
        failure = failures.get(cmd_name, failures.get("*"))
        if isinstance(failure, Exception):
            raise failure
        if failure == "no_output":
            return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

        if succeed_on_cmd is None or cmd_name == succeed_on_cmd:
            outdir_idx = cmd.index("--outdir") + 1
            staging_dir = Path(cmd[outdir_idx])
            input_path = Path(cmd[-1])
            staged_pdf = staging_dir / f"{input_path.stem}.pdf"
            staged_pdf.write_bytes(pdf_bytes)
            return subprocess.CompletedProcess(cmd, 0, stdout="ok", stderr="")

        raise FileNotFoundError(cmd_name)

    return _fake_run, recorded


# ---------------------------------------------------------------------------
# Path normalization tests (core_convert_to_pdf L173-L184)
# ---------------------------------------------------------------------------


def test_core_convert_to_pdf_omitted_output_filename(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """When output_filename is omitted, derive <stem>.pdf next to the source file."""
    src = _create_sample_docx(tmp_path / "quarterly_report.docx")
    fake_run, _ = _make_libreoffice_runner()
    monkeypatch.setattr(platform, "system", lambda: "Linux")
    monkeypatch.setattr(subprocess, "run", fake_run)

    result = core_convert_to_pdf(str(src))

    expected = str(tmp_path / "quarterly_report.pdf")
    assert result == expected
    assert Path(expected).is_file()


def test_core_convert_to_pdf_appends_pdf_extension_when_missing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Append .pdf when output_filename lacks a .pdf suffix, but preserve .PDF."""
    src = _create_sample_docx(tmp_path / "source.docx")
    fake_run, _ = _make_libreoffice_runner()
    monkeypatch.setattr(platform, "system", lambda: "Linux")
    monkeypatch.setattr(subprocess, "run", fake_run)

    without_ext = core_convert_to_pdf(str(src), str(tmp_path / "exported"))
    assert without_ext == str(tmp_path / "exported.pdf")
    assert Path(without_ext).is_file()

    upper_ext = core_convert_to_pdf(str(src), str(tmp_path / "UPPER.PDF"))
    assert upper_ext == str(tmp_path / "UPPER.PDF")
    assert Path(upper_ext).is_file()


def test_core_convert_to_pdf_relative_path_and_nested_nonexistent_dir(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Resolve relative paths against CWD and create missing parent directories."""
    monkeypatch.chdir(tmp_path)
    src = _create_sample_docx(tmp_path / "draft.docx")
    fake_run, _ = _make_libreoffice_runner()
    monkeypatch.setattr(platform, "system", lambda: "Linux")
    monkeypatch.setattr(subprocess, "run", fake_run)

    result = core_convert_to_pdf("draft.docx", "nested/exports/final_copy")

    expected = os.path.abspath(str(tmp_path / "nested" / "exports" / "final_copy.pdf"))
    assert result == expected
    assert Path(expected).is_file()
    assert src.is_file()


# ---------------------------------------------------------------------------
# LibreOffice pipeline on Linux and macOS (core_convert_to_pdf L205-L244)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("system_name", "expected_first_cmd"),
    [
        ("Linux", "libreoffice"),
        ("Darwin", "soffice"),
    ],
)
def test_core_convert_to_pdf_libreoffice_success_and_staging_cleanup(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    system_name: str,
    expected_first_cmd: str,
) -> None:
    """Verify LibreOffice arguments, os.replace destination move, and temp dir cleanup."""
    src = _create_sample_docx(tmp_path / "proposal.docx")
    dst = tmp_path / "out" / "custom_name.pdf"
    payload = b"%PDF-1.7 staged payload"
    fake_run, recorded = _make_libreoffice_runner(
        succeed_on_cmd=expected_first_cmd,
        pdf_bytes=payload,
    )
    monkeypatch.setattr(platform, "system", lambda: system_name)
    monkeypatch.setattr(subprocess, "run", fake_run)

    result = core_convert_to_pdf(str(src), str(dst))

    assert result == str(dst)
    assert dst.read_bytes() == payload
    assert len(recorded) == 1
    call = recorded[0]
    cmd = call["cmd"]
    assert cmd[0] == expected_first_cmd
    assert cmd[1:5] == ["--headless", "--convert-to", "pdf", "--outdir"]
    staging_dir = Path(cmd[5])
    assert staging_dir.parent == dst.parent
    assert staging_dir.name.startswith(".word_mcp_pdf_")
    assert not staging_dir.exists()
    assert cmd[6] == str(src.resolve())
    assert call["capture_output"] is True
    assert call["text"] is True
    assert call["timeout"] == 60
    assert call["check"] is True


@pytest.mark.parametrize(
    ("system_name", "first_cmd", "second_cmd"),
    [
        ("Linux", "libreoffice", "soffice"),
        (
            "Darwin",
            "soffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        ),
    ],
)
@pytest.mark.parametrize(
    "first_failure",
    [
        FileNotFoundError("binary not found"),
        subprocess.TimeoutExpired(cmd=["libreoffice"], timeout=60),
        subprocess.CalledProcessError(returncode=1, cmd=["libreoffice"], stderr="err"),
        "no_output",
    ],
    ids=["file_not_found", "timeout", "called_process_error", "missing_staged_pdf"],
)
def test_core_convert_to_pdf_retries_second_libreoffice_command(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    system_name: str,
    first_cmd: str,
    second_cmd: str,
    first_failure: Exception | str,
) -> None:
    """Retry the secondary LibreOffice command when the primary command fails."""
    src = _create_sample_docx(tmp_path / "retry_doc.docx")
    dst = tmp_path / "retry_out.pdf"
    fake_run, recorded = _make_libreoffice_runner(
        succeed_on_cmd=second_cmd,
        fail_with={first_cmd: first_failure},
    )
    monkeypatch.setattr(platform, "system", lambda: system_name)
    monkeypatch.setattr(subprocess, "run", fake_run)

    result = core_convert_to_pdf(str(src), str(dst))

    assert result == str(dst)
    assert dst.is_file()
    assert [entry["cmd"][0] for entry in recorded] == [first_cmd, second_cmd]
    # Ensure no temporary staging directories remain after retry or success.
    leftover_dirs = list(tmp_path.glob(".word_mcp_pdf_*"))
    assert leftover_dirs == []


# ---------------------------------------------------------------------------
# Fallback docx2pdf on Linux/macOS, Windows branches, unsupported platforms
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("system_name", "expected_cmds"),
    [
        ("Linux", ["libreoffice", "soffice"]),
        (
            "Darwin",
            ["soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"],
        ),
    ],
)
def test_core_convert_to_pdf_fallback_docx2pdf_success(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    system_name: str,
    expected_cmds: list[str],
) -> None:
    """Fall back to docx2pdf.convert when all LibreOffice commands fail."""
    src = _create_sample_docx(tmp_path / "fallback.docx")
    dst = tmp_path / "fallback.pdf"
    fake_run, recorded = _make_libreoffice_runner(
        fail_with={"*": FileNotFoundError("not installed")}
    )
    fake_module, calls = _make_fake_docx2pdf()
    monkeypatch.setattr(platform, "system", lambda: system_name)
    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    result = core_convert_to_pdf(str(src), str(dst))

    assert result == str(dst)
    assert dst.is_file()
    assert [entry["cmd"][0] for entry in recorded] == expected_cmds
    assert calls == [(str(src.resolve()), str(dst))]


@pytest.mark.parametrize("system_name", ["Linux", "Darwin"])
def test_core_convert_to_pdf_fallback_import_error_raises_configuration_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, system_name: str
) -> None:
    """Raise ConfigurationError when LibreOffice fails and docx2pdf cannot be imported."""
    src = _create_sample_docx(tmp_path / "no_tools.docx")
    dst = tmp_path / "no_tools.pdf"
    fake_run, _ = _make_libreoffice_runner(
        fail_with={"*": FileNotFoundError("soffice missing")}
    )
    monkeypatch.setattr(platform, "system", lambda: system_name)
    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setitem(sys.modules, "docx2pdf", None)

    with pytest.raises(ConfigurationError) as exc_info:
        core_convert_to_pdf(str(src), str(dst))

    assert "LibreOffice or docx2pdf" in str(exc_info.value)
    assert "soffice missing" in str(exc_info.value)
    assert exc_info.value.suggestion is not None


@pytest.mark.parametrize("system_name", ["Linux", "Darwin"])
def test_core_convert_to_pdf_fallback_runtime_error_raises_processing_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, system_name: str
) -> None:
    """Raise DocumentProcessingError when both LibreOffice and docx2pdf fail."""
    src = _create_sample_docx(tmp_path / "broken.docx")
    dst = tmp_path / "broken.pdf"
    fake_run, _ = _make_libreoffice_runner(
        fail_with={"*": subprocess.CalledProcessError(1, ["soffice"])}
    )
    fake_module, _ = _make_fake_docx2pdf(side_effect=RuntimeError("COM unavailable"))
    monkeypatch.setattr(platform, "system", lambda: system_name)
    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    with pytest.raises(DocumentProcessingError) as exc_info:
        core_convert_to_pdf(str(src), str(dst))

    message = str(exc_info.value)
    assert "LibreOffice error" in message
    assert "COM unavailable" in message
    assert exc_info.value.suggestion is not None


def test_core_convert_to_pdf_windows_success(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """On Windows, delegate directly to docx2pdf.convert."""
    src = _create_sample_docx(tmp_path / "win_doc.docx")
    dst = tmp_path / "win_out.pdf"
    fake_module, calls = _make_fake_docx2pdf()
    monkeypatch.setattr(platform, "system", lambda: "Windows")
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    result = core_convert_to_pdf(str(src), str(dst))

    assert result == str(dst)
    assert dst.is_file()
    assert calls == [(str(src.resolve()), str(dst))]


def test_core_convert_to_pdf_windows_import_error_raises_configuration_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """On Windows, missing docx2pdf raises ConfigurationError."""
    src = _create_sample_docx(tmp_path / "win_missing.docx")
    monkeypatch.setattr(platform, "system", lambda: "Windows")
    monkeypatch.setitem(sys.modules, "docx2pdf", None)

    with pytest.raises(ConfigurationError) as exc_info:
        core_convert_to_pdf(str(src), str(tmp_path / "out.pdf"))

    assert "docx2pdf is required" in str(exc_info.value)
    assert exc_info.value.suggestion is not None


def test_core_convert_to_pdf_windows_runtime_error_raises_processing_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """On Windows, a docx2pdf failure raises DocumentProcessingError."""
    src = _create_sample_docx(tmp_path / "win_fail.docx")
    fake_module, _ = _make_fake_docx2pdf(side_effect=RuntimeError("Word locked"))
    monkeypatch.setattr(platform, "system", lambda: "Windows")
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    with pytest.raises(DocumentProcessingError) as exc_info:
        core_convert_to_pdf(str(src), str(tmp_path / "out.pdf"))

    assert "Word locked" in str(exc_info.value)
    assert exc_info.value.suggestion is not None


def test_core_convert_to_pdf_unsupported_platform_raises_configuration_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Raise ConfigurationError on unsupported platforms such as FreeBSD."""
    src = _create_sample_docx(tmp_path / "bsd_doc.docx")
    monkeypatch.setattr(platform, "system", lambda: "FreeBSD")

    with pytest.raises(ConfigurationError) as exc_info:
        core_convert_to_pdf(str(src), str(tmp_path / "out.pdf"))

    assert "Unsupported platform for PDF conversion: FreeBSD" in str(exc_info.value)
    assert exc_info.value.suggestion is not None


# ---------------------------------------------------------------------------
# MCP wrapper contract tests (document_tools.convert_to_pdf)
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_mcp_convert_to_pdf_linux_success(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify document_tools.convert_to_pdf success payload on simulated Linux."""
    src = _create_sample_docx(tmp_path / "contract_doc.docx")
    fake_run, recorded = _make_libreoffice_runner(succeed_on_cmd="libreoffice")
    monkeypatch.setattr(platform, "system", lambda: "Linux")
    monkeypatch.setattr(subprocess, "run", fake_run)

    result = await document_tools.convert_to_pdf(str(src))

    expected_pdf = str(tmp_path / "contract_doc.pdf")
    assert result["status"] == "success"
    assert "successfully converted" in result["message"]
    assert result["pdf_path"] == expected_pdf
    assert Path(expected_pdf).is_file()
    assert len(recorded) == 1
    assert recorded[0]["cmd"][0] == "libreoffice"


@pytest.mark.asyncio
async def test_mcp_convert_to_pdf_translates_configuration_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify @tool_boundary translates ConfigurationError into canonical OperationError."""
    src = _create_sample_docx(tmp_path / "config_err.docx")
    fake_run, _ = _make_libreoffice_runner(
        fail_with={"*": FileNotFoundError("no libreoffice")}
    )
    monkeypatch.setattr(platform, "system", lambda: "Linux")
    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setitem(sys.modules, "docx2pdf", None)

    result = await document_tools.convert_to_pdf(
        str(src), str(tmp_path / "config_err.pdf")
    )

    assert result["status"] == "error"
    assert result["error_type"] == "configuration"
    assert result["recoverable"] is False
    assert "LibreOffice or docx2pdf" in result["message"]
    assert "Operation: convert to PDF" in result["message"]
    assert isinstance(result["suggestion"], str) and result["suggestion"]


@pytest.mark.asyncio
async def test_mcp_convert_to_pdf_translates_document_processing_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify @tool_boundary translates DocumentProcessingError into canonical OperationError."""
    src = _create_sample_docx(tmp_path / "proc_err.docx")
    fake_run, _ = _make_libreoffice_runner(
        fail_with={"*": subprocess.TimeoutExpired(cmd=["libreoffice"], timeout=60)}
    )
    fake_module, _ = _make_fake_docx2pdf(
        side_effect=RuntimeError("fallback export failed")
    )
    monkeypatch.setattr(platform, "system", lambda: "Linux")
    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    result = await document_tools.convert_to_pdf(
        str(src), str(tmp_path / "proc_err.pdf")
    )

    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert result["recoverable"] is True
    assert "fallback export failed" in result["message"]
    assert "Operation: convert to PDF" in result["message"]
    assert isinstance(result["suggestion"], str) and result["suggestion"]
