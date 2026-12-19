"""Tests for the extended document tools in document_tools."""

import asyncio
import importlib.util
import signal
import subprocess
import threading
import time
from collections.abc import Generator
from pathlib import Path
from typing import Any
from unittest.mock import Mock, patch

import pytest
from docx import Document

from word_mcp.core import document as core_document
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
async def test_convert_to_pdf_windows_isolated_atomic_staging(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test Windows docx2pdf conversion runs in an isolated subprocess with atomic staging."""
    output_file = tmp_path / "output.pdf"
    captured_cmd: list[str] = []
    captured_kwargs: dict[str, Any] = {}

    def fake_popen(cmd: list[str], **kwargs: Any) -> Mock:
        captured_cmd.extend(cmd)
        captured_kwargs.update(kwargs)
        staged_target = Path(cmd[-1])
        assert staged_target != output_file
        assert staged_target.parent == output_file.parent
        staged_target.write_bytes(b"%PDF-1.4\nwindows-test\n")

        proc = Mock()
        proc.pid = 4242
        proc.returncode = 0
        proc.communicate.return_value = ("docx2pdf stdout noise\n", "")
        return proc

    with (
        patch("platform.system", return_value="Windows"),
        patch("importlib.util.find_spec", return_value=object()),
        patch("subprocess.Popen", side_effect=fake_popen),
    ):
        result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))

    assert result["status"] == "success"
    assert "successfully converted" in result["message"]
    assert result["pdf_path"] == str(output_file)
    assert output_file.read_bytes() == b"%PDF-1.4\nwindows-test\n"
    assert captured_cmd[1] == "-c"
    assert captured_cmd[3] == temp_docx_file
    assert captured_kwargs["stdout"] is subprocess.PIPE
    assert captured_kwargs["stderr"] is subprocess.PIPE
    assert captured_kwargs["text"] is True
    # Ensure no leftover staging temp files remain
    assert [p.name for p in tmp_path.iterdir() if p.name.startswith(".output.")] == []


def test_convert_to_pdf_docx2pdf_timeout_terminates_and_preserves_target(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test docx2pdf timeout kills worker, raises DocumentProcessingError, and preserves target."""
    output_file = tmp_path / "existing.pdf"
    output_file.write_bytes(b"%PDF-1.4\noriginal\n")

    proc = Mock()
    proc.pid = 5151
    proc.communicate.side_effect = [
        subprocess.TimeoutExpired(
            cmd=["python"], timeout=1, output="", stderr="Word COM dialog hung"
        ),
        ("", ""),
    ]

    with (
        patch("platform.system", return_value="Windows"),
        patch("importlib.util.find_spec", return_value=object()),
        patch("subprocess.Popen", return_value=proc),
        patch("os.killpg") as mock_killpg,
        patch.object(core_document, "PDF_CONVERSION_TIMEOUT_SECONDS", 1),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    assert "timed out" in str(exc_info.value)
    assert "Word COM dialog hung" in str(exc_info.value)
    if hasattr(mock_killpg, "assert_called_once") and core_document.os.name != "nt":
        mock_killpg.assert_called_once_with(5151, signal.SIGKILL)
    # Pre-existing target must remain untouched and no temp file left behind
    assert output_file.read_bytes() == b"%PDF-1.4\noriginal\n"
    assert [p.name for p in tmp_path.iterdir() if p.name.startswith(".existing.")] == []


def test_convert_to_pdf_docx2pdf_failure_preserves_target_and_diagnostics(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test docx2pdf failure captures diagnostics and preserves any existing PDF."""
    output_file = tmp_path / "existing.pdf"
    output_file.write_bytes(b"%PDF-1.4\noriginal\n")

    proc = Mock()
    proc.pid = 6161
    proc.returncode = 1
    proc.communicate.return_value = ("", "NotImplementedError: Word unavailable")

    with (
        patch("platform.system", return_value="Windows"),
        patch("importlib.util.find_spec", return_value=object()),
        patch("subprocess.Popen", return_value=proc),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    assert "NotImplementedError: Word unavailable" in str(exc_info.value)
    assert output_file.read_bytes() == b"%PDF-1.4\noriginal\n"
    assert [p.name for p in tmp_path.iterdir() if p.name.startswith(".existing.")] == []


def test_convert_to_pdf_linux_libreoffice_profile_and_process_isolation(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test LibreOffice runs with start_new_session, isolated UserInstallation, and cleanup."""
    output_file = tmp_path / "converted.pdf"
    observed_cmd: list[str] = []
    observed_kwargs: dict[str, Any] = {}
    observed_profile_dir: Path | None = None
    observed_staging_dir: Path | None = None

    def fake_popen(cmd: list[str], **kwargs: Any) -> Mock:
        nonlocal observed_profile_dir, observed_staging_dir
        observed_cmd.extend(cmd)
        observed_kwargs.update(kwargs)

        user_install_arg = next(
            arg for arg in cmd if arg.startswith("-env:UserInstallation=")
        )
        profile_uri = user_install_arg.split("=", 1)[1]
        assert profile_uri.startswith("file://")
        observed_profile_dir = Path(profile_uri.removeprefix("file://"))
        assert observed_profile_dir.is_dir()

        outdir_idx = cmd.index("--outdir") + 1
        observed_staging_dir = Path(cmd[outdir_idx])
        assert observed_staging_dir.parent == output_file.parent
        staged_pdf = observed_staging_dir / (Path(temp_docx_file).stem + ".pdf")
        staged_pdf.write_bytes(b"%PDF-1.4\nlibreoffice-ok\n")

        proc = Mock()
        proc.pid = 7001
        proc.returncode = 0
        proc.communicate.return_value = ("convert ok\n", "")
        return proc

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.Popen", side_effect=fake_popen),
    ):
        pdf_path = core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    assert pdf_path == str(output_file)
    assert output_file.read_bytes() == b"%PDF-1.4\nlibreoffice-ok\n"
    assert observed_cmd[0] == "libreoffice"
    assert observed_kwargs["start_new_session"] is True
    assert observed_kwargs["stdout"] is subprocess.PIPE
    assert observed_kwargs["stderr"] is subprocess.PIPE
    assert observed_kwargs["text"] is True
    # Temporary profile and staging directories must be cleaned up
    assert observed_profile_dir is not None and not observed_profile_dir.exists()
    assert observed_staging_dir is not None and not observed_staging_dir.exists()


def test_convert_to_pdf_linux_libreoffice_timeout_kills_pg_without_retry(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test LibreOffice timeout kills process group and raises immediately without retrying aliases."""
    output_file = tmp_path / "timeout.pdf"
    spawned_commands: list[str] = []
    observed_profile_dirs: list[Path] = []
    observed_staging_dirs: list[Path] = []

    def fake_popen(cmd: list[str], **kwargs: Any) -> Mock:
        spawned_commands.append(cmd[0])
        user_install_arg = next(
            arg for arg in cmd if arg.startswith("-env:UserInstallation=")
        )
        observed_profile_dirs.append(
            Path(user_install_arg.split("=", 1)[1].removeprefix("file://"))
        )
        observed_staging_dirs.append(Path(cmd[cmd.index("--outdir") + 1]))

        proc = Mock()
        proc.pid = 8080
        proc.communicate.side_effect = [
            subprocess.TimeoutExpired(
                cmd=cmd, timeout=1, output="", stderr="filter deadlock"
            ),
            ("", ""),
        ]
        return proc

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.Popen", side_effect=fake_popen),
        patch("os.killpg") as mock_killpg,
        patch.object(core_document, "PDF_CONVERSION_TIMEOUT_SECONDS", 1),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    # Must NOT retry 'soffice' after 'libreoffice' times out
    assert spawned_commands == ["libreoffice"]
    mock_killpg.assert_called_once_with(8080, signal.SIGKILL)
    assert "timed out" in str(exc_info.value)
    assert "filter deadlock" in str(exc_info.value)
    assert not output_file.exists()
    assert all(not p.exists() for p in observed_profile_dirs)
    assert all(not p.exists() for p in observed_staging_dirs)


def test_convert_to_pdf_linux_libreoffice_timeout_handles_process_lookup_error(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test ProcessLookupError during os.killpg is handled cleanly when process group already exited."""
    output_file = tmp_path / "timeout_exited.pdf"

    proc = Mock()
    proc.pid = 9090
    proc.communicate.side_effect = [
        subprocess.TimeoutExpired(cmd=["libreoffice"], timeout=1, stderr="late exit"),
        ("", ""),
    ]

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.Popen", return_value=proc),
        patch("os.killpg", side_effect=ProcessLookupError) as mock_killpg,
        patch.object(core_document, "PDF_CONVERSION_TIMEOUT_SECONDS", 1),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    mock_killpg.assert_called_once_with(9090, signal.SIGKILL)
    assert "timed out" in str(exc_info.value)
    assert "late exit" in str(exc_info.value)


def test_convert_to_pdf_linux_libreoffice_nonzero_no_retry_and_preserves_stderr(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test non-zero LibreOffice exit does not retry second alias and preserves stderr."""
    output_file = tmp_path / "failed.pdf"
    spawned_commands: list[str] = []

    def fake_popen(cmd: list[str], **kwargs: Any) -> Mock:
        spawned_commands.append(cmd[0])
        proc = Mock()
        proc.pid = 7777
        proc.returncode = 1
        proc.communicate.return_value = ("", "Error: source file could not be loaded")
        return proc

    # Case 1: docx2pdf unavailable -> ConfigurationError includes LibreOffice stderr
    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.Popen", side_effect=fake_popen),
        patch.object(importlib.util, "find_spec", return_value=None),
    ):
        with pytest.raises(ConfigurationError) as cfg_exc:
            core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    assert spawned_commands == ["libreoffice"]
    assert "Error: source file could not be loaded" in str(cfg_exc.value)

    # Case 2: docx2pdf fallback fails -> DocumentProcessingError includes LibreOffice stderr
    spawned_commands.clear()
    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.Popen", side_effect=fake_popen),
        patch.object(importlib.util, "find_spec", return_value=object()),
    ):
        with pytest.raises(DocumentProcessingError) as proc_exc:
            core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    # First call is 'libreoffice', second call is python worker for docx2pdf fallback (never 'soffice')
    assert spawned_commands[0] == "libreoffice"
    assert "soffice" not in spawned_commands
    assert "Error: source file could not be loaded" in str(proc_exc.value)


def test_convert_to_pdf_linux_libreoffice_retries_on_file_not_found(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test missing first LibreOffice alias falls through to the second alias."""
    output_file = tmp_path / "alias_fallback.pdf"
    spawned_commands: list[str] = []

    def fake_popen(cmd: list[str], **kwargs: Any) -> Mock:
        spawned_commands.append(cmd[0])
        if cmd[0] == "libreoffice":
            raise FileNotFoundError("libreoffice not found")

        outdir = Path(cmd[cmd.index("--outdir") + 1])
        (outdir / (Path(temp_docx_file).stem + ".pdf")).write_bytes(b"%PDF-1.4\nok\n")
        proc = Mock()
        proc.pid = 7788
        proc.returncode = 0
        proc.communicate.return_value = ("", "")
        return proc

    with (
        patch("platform.system", return_value="Linux"),
        patch("subprocess.Popen", side_effect=fake_popen),
    ):
        pdf_path = core_document.core_convert_to_pdf(temp_docx_file, str(output_file))

    assert spawned_commands == ["libreoffice", "soffice"]
    assert pdf_path == str(output_file)
    assert output_file.read_bytes() == b"%PDF-1.4\nok\n"


@pytest.mark.asyncio  # type: ignore[misc]
async def test_convert_to_pdf_offloads_blocking_work_to_thread(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test async convert_to_pdf offloads blocking conversion so the event loop stays responsive."""
    output_file = tmp_path / "threaded.pdf"
    main_thread_id = threading.get_ident()
    worker_thread_id: int | None = None
    tick_ran = False

    def slow_convert(filename: str, out: str | None = None) -> str:
        nonlocal worker_thread_id
        worker_thread_id = threading.get_ident()
        time.sleep(0.1)
        assert out is not None
        Path(out).write_bytes(b"%PDF-1.4\nthreaded\n")
        return out

    async def ticker() -> None:
        nonlocal tick_ran
        await asyncio.sleep(0.02)
        tick_ran = True

    with patch.object(document_tools, "core_convert_to_pdf", side_effect=slow_convert):
        convert_task = asyncio.create_task(
            document_tools.convert_to_pdf(temp_docx_file, str(output_file))
        )
        tick_task = asyncio.create_task(ticker())
        result, _ = await asyncio.gather(convert_task, tick_task)

    assert result["status"] == "success"
    assert result["pdf_path"] == str(output_file)
    assert worker_thread_id is not None and worker_thread_id != main_thread_id
    assert tick_ran is True
