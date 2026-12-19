"""Tests for the extended document tools in document_tools."""

from collections.abc import Generator
from pathlib import Path
from unittest.mock import Mock, patch

import pytest
from docx import Document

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
@patch("platform.system", return_value="Windows")
@patch("docx2pdf.convert")
async def test_convert_to_pdf_windows(
    mock_convert: Mock, mock_system: Mock, temp_docx_file: str, tmp_path: Path
) -> None:
    """Test converting a document to PDF on Windows via same-directory staging."""
    output_file = tmp_path / "output.pdf"
    staged_paths: list[Path] = []

    def fake_convert(src: str, dst: str) -> None:
        assert src == temp_docx_file
        staged = Path(dst)
        staged_paths.append(staged)
        assert staged != output_file
        assert staged.parent == output_file.parent
        assert staged.suffix == ".pdf"
        staged.write_bytes(b"%PDF-1.4\nstaged windows pdf\n")

    mock_convert.side_effect = fake_convert

    result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))
    mock_convert.assert_called_once()
    assert len(staged_paths) == 1
    assert result["status"] == "success"
    assert "successfully converted" in result["message"]
    assert output_file.read_bytes() == b"%PDF-1.4\nstaged windows pdf\n"
    assert not staged_paths[0].exists()
    leftovers = [
        p.name
        for p in tmp_path.iterdir()
        if p.name not in {"test_document.docx", "output.pdf"}
    ]
    assert leftovers == []


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize("failure_mode", ["exception", "empty_output"])
@patch("platform.system", return_value="Windows")
@patch("docx2pdf.convert")
async def test_convert_to_pdf_windows_failure_preserves_existing_and_cleans_up(
    mock_convert: Mock,
    mock_system: Mock,
    failure_mode: str,
    temp_docx_file: str,
    tmp_path: Path,
) -> None:
    """Failed or empty Windows docx2pdf exports must clean up staged files and keep existing PDFs."""
    output_file = tmp_path / "output.pdf"
    original_pdf = b"%PDF-1.4\nexisting valid pdf\n"
    output_file.write_bytes(original_pdf)

    def failing_convert(src: str, dst: str) -> None:
        staged = Path(dst)
        assert staged != output_file
        assert staged.parent == output_file.parent
        assert staged.suffix == ".pdf"
        if failure_mode == "exception":
            staged.write_bytes(b"corrupt partial bytes")
            raise RuntimeError("Word COM failure")
        # empty_output: leave staged file empty (0 bytes)

    mock_convert.side_effect = failing_convert

    result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))
    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert output_file.read_bytes() == original_pdf
    leftovers = [
        p.name
        for p in tmp_path.iterdir()
        if p.name not in {"test_document.docx", "output.pdf"}
    ]
    assert leftovers == []


@pytest.mark.asyncio  # type: ignore[misc]
@pytest.mark.parametrize("failure_mode", ["exception", "empty_output"])
@patch("platform.system", return_value="Linux")
@patch("subprocess.run", side_effect=FileNotFoundError("libreoffice not found"))
@patch("docx2pdf.convert")
async def test_convert_to_pdf_linux_fallback_failure_preserves_existing_and_cleans_up(
    mock_convert: Mock,
    mock_run: Mock,
    mock_system: Mock,
    failure_mode: str,
    temp_docx_file: str,
    tmp_path: Path,
) -> None:
    """Failed or empty Linux/macOS docx2pdf fallback exports must clean up staged files."""
    output_file = tmp_path / "output.pdf"
    original_pdf = b"%PDF-1.4\nexisting linux pdf\n"
    output_file.write_bytes(original_pdf)

    def failing_convert(src: str, dst: str) -> None:
        staged = Path(dst)
        assert staged != output_file
        assert staged.parent == output_file.parent
        assert staged.suffix == ".pdf"
        if failure_mode == "exception":
            staged.write_bytes(b"partial fallback bytes")
            raise RuntimeError("docx2pdf fallback failure")

    mock_convert.side_effect = failing_convert

    result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))
    assert result["status"] == "error"
    assert result["error_type"] == "document_processing"
    assert output_file.read_bytes() == original_pdf
    leftovers = [
        p.name
        for p in tmp_path.iterdir()
        if p.name not in {"test_document.docx", "output.pdf"}
    ]
    assert leftovers == []


@pytest.mark.asyncio  # type: ignore[misc]
@patch("platform.system", return_value="Linux")
@patch("subprocess.run", side_effect=FileNotFoundError("libreoffice not found"))
@patch("docx2pdf.convert")
async def test_convert_to_pdf_linux_fallback_staged_success(
    mock_convert: Mock,
    mock_run: Mock,
    mock_system: Mock,
    temp_docx_file: str,
    tmp_path: Path,
) -> None:
    """Linux/macOS docx2pdf fallback stages output in target dir and replaces atomically."""
    output_file = tmp_path / "fallback.pdf"

    def ok_convert(src: str, dst: str) -> None:
        staged = Path(dst)
        assert staged != output_file
        assert staged.parent == output_file.parent
        assert staged.suffix == ".pdf"
        staged.write_bytes(b"%PDF-1.4\nfallback pdf\n")

    mock_convert.side_effect = ok_convert

    result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))
    assert result["status"] == "success"
    assert output_file.read_bytes() == b"%PDF-1.4\nfallback pdf\n"
    leftovers = [
        p.name
        for p in tmp_path.iterdir()
        if p.name not in {"test_document.docx", "fallback.pdf"}
    ]
    assert leftovers == []


@pytest.mark.asyncio  # type: ignore[misc]
@patch("platform.system", return_value="Linux")
@patch("subprocess.run")
async def test_convert_to_pdf_libreoffice_preserves_regular_mode_not_symlink(
    mock_run: Mock,
    mock_system: Mock,
    temp_docx_file: str,
    tmp_path: Path,
) -> None:
    """LibreOffice commit preserves regular target mode without following symlinks."""
    import os
    import stat

    if os.name != "posix":
        pytest.skip("POSIX file mode assertions require a POSIX host")

    output_file = tmp_path / "libre.pdf"
    output_file.write_bytes(b"%PDF-1.4\nold\n")
    os.chmod(output_file, 0o640)

    def fake_lo(cmd: list[str], **kwargs: object) -> Mock:
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        (outdir / "test_document.pdf").write_bytes(b"%PDF-1.4\nnew lo\n")
        return Mock(returncode=0)

    mock_run.side_effect = fake_lo

    result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))
    assert result["status"] == "success"
    assert output_file.read_bytes() == b"%PDF-1.4\nnew lo\n"
    assert stat.S_IMODE(output_file.stat().st_mode) == 0o640
