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
    """Test converting a document to PDF on Windows."""
    output_file = tmp_path / "output.pdf"
    result = await document_tools.convert_to_pdf(temp_docx_file, str(output_file))
    mock_convert.assert_called_once_with(temp_docx_file, str(output_file))
    assert result["status"] == "success"
    assert "successfully converted" in result["message"]


def test_core_convert_to_pdf_linux_resolves_executable(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test Linux PDF conversion resolves LibreOffice via shutil.which and uses shell=False."""
    from word_mcp.core.document import core_convert_to_pdf

    output_file = tmp_path / "linux_output.pdf"

    def fake_run(cmd: list[str], **kwargs: object) -> Mock:
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        staged_pdf = outdir / f"{Path(temp_docx_file).stem}.pdf"
        staged_pdf.write_bytes(b"%PDF-1.4\n")
        return Mock(returncode=0)

    with (
        patch("platform.system", return_value="Linux"),
        patch(
            "word_mcp.core.document.shutil.which",
            side_effect=lambda name: (
                "/usr/bin/libreoffice" if name == "libreoffice" else None
            ),
        ) as mock_which,
        patch(
            "word_mcp.core.document.subprocess.run", side_effect=fake_run
        ) as mock_run,
    ):
        result_path = core_convert_to_pdf(temp_docx_file, str(output_file))

    assert result_path == str(output_file)
    assert output_file.is_file()
    mock_which.assert_called_once_with("libreoffice")
    called_cmd = mock_run.call_args.args[0]
    assert called_cmd[0] == "/usr/bin/libreoffice"
    assert mock_run.call_args.kwargs["shell"] is False


def test_core_convert_to_pdf_macos_bundle_fallback(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test macOS PDF conversion falls back to the LibreOffice.app bundle path via shutil.which."""
    from word_mcp.core.document import core_convert_to_pdf

    bundle_bin = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    output_file = tmp_path / "macos_output.pdf"

    def fake_run(cmd: list[str], **kwargs: object) -> Mock:
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        staged_pdf = outdir / f"{Path(temp_docx_file).stem}.pdf"
        staged_pdf.write_bytes(b"%PDF-1.4\n")
        return Mock(returncode=0)

    with (
        patch("platform.system", return_value="Darwin"),
        patch(
            "word_mcp.core.document.shutil.which",
            side_effect=lambda name: bundle_bin if name == bundle_bin else None,
        ) as mock_which,
        patch(
            "word_mcp.core.document.subprocess.run", side_effect=fake_run
        ) as mock_run,
    ):
        result_path = core_convert_to_pdf(temp_docx_file, str(output_file))

    assert result_path == str(output_file)
    assert output_file.is_file()
    assert [call.args[0] for call in mock_which.call_args_list] == [
        "soffice",
        bundle_bin,
    ]
    called_cmd = mock_run.call_args.args[0]
    assert called_cmd[0] == bundle_bin
    assert mock_run.call_args.kwargs["shell"] is False


def test_core_convert_to_pdf_missing_libreoffice_preserves_last_error(
    temp_docx_file: str, tmp_path: Path
) -> None:
    """Test missing LibreOffice binaries record FileNotFoundError for fallback diagnostics."""
    from word_mcp.core.document import core_convert_to_pdf
    from word_mcp.exception import DocumentProcessingError

    output_file = tmp_path / "missing_lo_output.pdf"

    with (
        patch("platform.system", return_value="Linux"),
        patch("word_mcp.core.document.shutil.which", return_value=None) as mock_which,
        patch("word_mcp.core.document.subprocess.run") as mock_run,
        patch("docx2pdf.convert", side_effect=RuntimeError("docx2pdf unavailable")),
    ):
        with pytest.raises(DocumentProcessingError) as exc_info:
            core_convert_to_pdf(temp_docx_file, str(output_file))

    mock_run.assert_not_called()
    assert [call.args[0] for call in mock_which.call_args_list] == [
        "libreoffice",
        "soffice",
    ]
    assert "LibreOffice executable 'soffice' was not found." in str(exc_info.value)
    assert "docx2pdf unavailable" in str(exc_info.value)
