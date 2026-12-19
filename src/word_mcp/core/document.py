"""
Core document operations for Word Document Server.

This module provides functionality for document lifecycle management,
including creation, copying, merging, and conversion.
"""

import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path, PureWindowsPath
from re import Pattern
from typing import Any

from docx import Document
from docx.document import Document as DocumentType
from docx.text.paragraph import Paragraph

from word_mcp.core.document_context import atomic_write_target, document_context
from word_mcp.core.styles import (
    DEFAULT_SETTINGS,
    StyleSettings,
    copy_run_formatting,
    ensure_heading_style,
    ensure_table_style,
)
from word_mcp.core.tables import copy_table
from word_mcp.exception import ConfigurationError, DocumentProcessingError
from word_mcp.utils.document_utils import ensure_docx_extension


MAX_FIND_TEXT_MATCHES = 100
FIND_TEXT_CONTEXT_BEFORE = 40
FIND_TEXT_CONTEXT_AFTER = 60
MAX_READ_RANGE_CHARS = 50_000
DEFAULT_PDF_CONVERSION_TIMEOUT = 60.0

_DOCX2PDF_MISSING_EXIT_CODE = 127
_DOCX2PDF_MISSING_MARKER = "WORD_MCP_DOCX2PDF_MISSING:"
_DOCX2PDF_SUBPROCESS_SCRIPT = (
    "import sys\n"
    "try:\n"
    "    from docx2pdf import convert\n"
    "except ImportError as exc:\n"
    f"    sys.stderr.write(f'{_DOCX2PDF_MISSING_MARKER} {{exc}}\\n')\n"
    f"    sys.exit({_DOCX2PDF_MISSING_EXIT_CODE})\n"
    "convert(sys.argv[1], sys.argv[2])\n"
)


@dataclass(frozen=True)
class _PdfEngineFailure:
    """Structured outcome when a PDF conversion engine cannot complete."""

    engine: str
    missing: bool
    detail: str


def core_create_document(
    filename: str,
    title: str | None = None,
    author: str | None = None,
    style_settings: dict[str, Any] | StyleSettings | None = None,
) -> str:
    """Create a new Word document with optional metadata.

    Args:
        filename: Path to the document to create.
        title: Optional title metadata.
        author: Optional author metadata.

    Returns:
        The path to the created document.
    """
    doc: DocumentType = Document()

    if title:
        doc.core_properties.title = title
    if author:
        doc.core_properties.author = author

    # Initialize style settings
    if isinstance(style_settings, dict):
        settings = StyleSettings(**style_settings)
    elif isinstance(style_settings, StyleSettings):
        settings = style_settings
    else:
        settings = DEFAULT_SETTINGS

    ensure_heading_style(doc, settings=settings)
    ensure_table_style(doc)

    with atomic_write_target(filename) as tmp_path:
        doc.save(str(tmp_path))
    return filename


def core_copy_document(
    source_filename: str, destination_filename: str | None = None
) -> str:
    """Create a copy of a Word document atomically, raising on failure."""
    source_filename = ensure_docx_extension(source_filename)
    if not os.path.exists(source_filename):
        raise FileNotFoundError(f"Source document '{source_filename}' does not exist.")

    if destination_filename:
        dest_path = ensure_docx_extension(destination_filename)
    else:
        base, ext = os.path.splitext(source_filename)
        dest_path = f"{base}_copy{ext}"

    with atomic_write_target(dest_path) as tmp_path:
        shutil.copy2(source_filename, str(tmp_path))
    return dest_path


def _copy_paragraph_preserving_runs(
    paragraph: Paragraph, target_doc: DocumentType
) -> None:
    """Copy a paragraph into target_doc while preserving individual run formatting."""
    from docx.oxml.ns import qn
    from docx.text.run import Run

    has_child_runs = any(
        child.tag in (qn("w:r"), qn("w:hyperlink")) for child in paragraph._p
    )
    if not has_child_runs:
        new_paragraph = target_doc.add_paragraph(paragraph.text)
    else:
        new_paragraph = target_doc.add_paragraph()
        for child in paragraph._p:
            if child.tag == qn("w:r"):
                src_run = Run(child, paragraph)
                new_run = new_paragraph.add_run(src_run.text)
                copy_run_formatting(src_run, new_run)
            elif child.tag == qn("w:hyperlink"):
                for h_child in child:
                    if h_child.tag == qn("w:r"):
                        src_run = Run(h_child, paragraph)
                        new_run = new_paragraph.add_run(src_run.text)
                        copy_run_formatting(src_run, new_run)

    try:
        if paragraph.style and paragraph.style.name in target_doc.styles:
            new_paragraph.style = paragraph.style.name
    except (KeyError, AttributeError):
        pass
    if paragraph.paragraph_format.alignment is not None:
        new_paragraph.paragraph_format.alignment = paragraph.paragraph_format.alignment


def core_merge_documents(
    target_filename: str,
    source_filenames: list[str],
    add_page_breaks: bool = True,
) -> str:
    """Merge multiple Word documents into a single document.

    Args:
        target_filename: Path to the target document.
        source_filenames: List of source document paths.
        add_page_breaks: Whether to add page breaks between documents.

    Returns:
        The path to the merged document.
    """
    target_doc: DocumentType = Document()

    for i, filename in enumerate(source_filenames):
        doc_filename = ensure_docx_extension(filename)
        with document_context(doc_filename, mode="read") as source_doc:
            if add_page_breaks and i > 0:
                target_doc.add_page_break()

            para_map = {id(p._p): p for p in source_doc.paragraphs}
            table_map = {id(t._tbl): t for t in source_doc.tables}
            for child in source_doc.element.body:
                cid = id(child)
                if cid in para_map:
                    _copy_paragraph_preserving_runs(para_map[cid], target_doc)
                elif cid in table_map:
                    copy_table(table_map[cid], target_doc)

    with atomic_write_target(target_filename) as tmp_path:
        target_doc.save(str(tmp_path))
    return target_filename


def _get_libreoffice_commands(system: str) -> list[str]:
    """Return ordered LibreOffice binary candidates for the target OS."""
    if system == "Linux":
        return ["libreoffice", "soffice"]
    if system == "Darwin":
        return [
            "soffice",
            "libreoffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        ]
    if system == "Windows":
        candidates: list[str] = ["soffice", "soffice.exe"]
        program_dirs: list[str] = []
        for env_key, default_dir in (
            ("PROGRAMFILES", r"C:\Program Files"),
            ("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
        ):
            base = os.environ.get(env_key) or default_dir
            if base and base not in program_dirs:
                program_dirs.append(base)
        for default_dir in (r"C:\Program Files", r"C:\Program Files (x86)"):
            if default_dir not in program_dirs:
                program_dirs.append(default_dir)
        for base in program_dirs:
            candidate = str(
                PureWindowsPath(base) / "LibreOffice" / "program" / "soffice.exe"
            )
            if candidate not in candidates:
                candidates.append(candidate)
        local_app_data = os.environ.get("LOCALAPPDATA")
        if local_app_data:
            user_candidate = str(
                PureWindowsPath(local_app_data)
                / "Programs"
                / "LibreOffice"
                / "program"
                / "soffice.exe"
            )
            if user_candidate not in candidates:
                candidates.append(user_candidate)
        return candidates
    return []


def _format_subprocess_output(stdout: str | None, stderr: str | None) -> str:
    """Combine captured subprocess streams into a concise diagnostic string."""
    parts = [part.strip() for part in (stderr, stdout) if part and part.strip()]
    return " | ".join(parts)


def _convert_with_libreoffice(
    filename: str,
    output_filename: str,
    output_dir: str,
    system: str,
    timeout: float,
) -> _PdfEngineFailure | None:
    """Attempt PDF conversion using LibreOffice with an isolated user profile."""
    lo_commands = _get_libreoffice_commands(system)
    runtime_error: str | None = None
    last_missing: str | None = None

    for cmd_name in lo_commands:
        try:
            with tempfile.TemporaryDirectory(
                dir=output_dir, prefix=".word_mcp_pdf_"
            ) as staging_dir:
                profile_dir = os.path.join(staging_dir, "lo_profile")
                os.makedirs(profile_dir, exist_ok=True)
                profile_uri = Path(profile_dir).resolve().as_uri()
                cmd = [
                    cmd_name,
                    f"-env:UserInstallation={profile_uri}",
                    "--headless",
                    "--norestore",
                    "--nolockcheck",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    staging_dir,
                    filename,
                ]
                subprocess.run(
                    cmd,
                    stdin=subprocess.DEVNULL,
                    capture_output=True,
                    text=True,
                    timeout=timeout,
                    check=True,
                )

                base_name = os.path.basename(filename)
                pdf_base_name = os.path.splitext(base_name)[0] + ".pdf"
                staged_pdf = os.path.join(staging_dir, pdf_base_name)

                if not os.path.isfile(staged_pdf):
                    raise subprocess.SubprocessError(
                        "LibreOffice exited cleanly without producing a PDF output file."
                    )

                os.replace(staged_pdf, output_filename)
            return None
        except FileNotFoundError as exc:
            last_missing = str(exc)
            continue
        except subprocess.CalledProcessError as exc:
            details = _format_subprocess_output(exc.stdout, exc.stderr)
            runtime_error = (
                f"LibreOffice ({cmd_name}) failed with exit code {exc.returncode}"
                + (f": {details}" if details else ".")
            )
            continue
        except subprocess.SubprocessError as exc:
            runtime_error = f"LibreOffice ({cmd_name}) failed: {exc}"
            continue

    if runtime_error is not None:
        return _PdfEngineFailure(
            engine="LibreOffice", missing=False, detail=runtime_error
        )

    return _PdfEngineFailure(
        engine="LibreOffice",
        missing=True,
        detail=last_missing or "LibreOffice binary not found.",
    )


def _convert_with_docx2pdf(
    filename: str,
    output_filename: str,
    output_dir: str,
    timeout: float,
) -> _PdfEngineFailure | None:
    """Attempt PDF conversion using docx2pdf inside an isolated child Python process."""
    try:
        with tempfile.TemporaryDirectory(
            dir=output_dir, prefix=".word_mcp_pdf_"
        ) as staging_dir:
            if filename.endswith(".docx"):
                staged_input = filename
            else:
                staged_input = os.path.join(staging_dir, "input.docx")
                shutil.copy2(filename, staged_input)

            staged_output = os.path.join(staging_dir, "output.pdf")

            proc = subprocess.run(
                [
                    sys.executable,
                    "-c",
                    _DOCX2PDF_SUBPROCESS_SCRIPT,
                    staged_input,
                    staged_output,
                ],
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                timeout=timeout,
                check=False,
            )

            if proc.returncode != 0:
                stderr_text = (proc.stderr or "").strip()
                stdout_text = (proc.stdout or "").strip()
                if (
                    proc.returncode == _DOCX2PDF_MISSING_EXIT_CODE
                    and _DOCX2PDF_MISSING_MARKER in stderr_text
                ):
                    detail = stderr_text.split(_DOCX2PDF_MISSING_MARKER, 1)[1].strip()
                    return _PdfEngineFailure(
                        engine="docx2pdf",
                        missing=True,
                        detail=detail or "docx2pdf is not installed.",
                    )
                details = _format_subprocess_output(stdout_text, stderr_text)
                return _PdfEngineFailure(
                    engine="docx2pdf",
                    missing=False,
                    detail=(
                        f"docx2pdf subprocess failed with exit code {proc.returncode}"
                        + (f": {details}" if details else ".")
                    ),
                )

            if not os.path.isfile(staged_output):
                return _PdfEngineFailure(
                    engine="docx2pdf",
                    missing=False,
                    detail="docx2pdf exited cleanly without producing a PDF output file.",
                )

            os.replace(staged_output, output_filename)
        return None
    except subprocess.TimeoutExpired:
        return _PdfEngineFailure(
            engine="docx2pdf",
            missing=False,
            detail=f"docx2pdf subprocess timed out after {timeout} seconds.",
        )
    except (subprocess.SubprocessError, OSError) as exc:
        return _PdfEngineFailure(
            engine="docx2pdf",
            missing=False,
            detail=f"docx2pdf subprocess failed: {exc}",
        )


def core_convert_to_pdf(
    filename: str,
    output_filename: str | None = None,
    *,
    timeout: float = DEFAULT_PDF_CONVERSION_TIMEOUT,
) -> str:
    """Convert a Word document to PDF format using an OS-ordered engine chain."""
    filename = os.path.abspath(filename)
    if not output_filename:
        base_name, _ = os.path.splitext(filename)
        output_filename = f"{base_name}.pdf"
    elif not output_filename.lower().endswith(".pdf"):
        output_filename = f"{output_filename}.pdf"

    if not os.path.isabs(output_filename):
        output_filename = os.path.abspath(output_filename)

    output_dir = os.path.dirname(output_filename) or os.path.abspath(".")
    os.makedirs(output_dir, exist_ok=True)

    system = platform.system()
    engine_chains: dict[str, tuple[str, ...]] = {
        "Windows": ("docx2pdf", "libreoffice"),
        "Darwin": ("libreoffice", "docx2pdf"),
        "Linux": ("libreoffice",),
    }

    engines = engine_chains.get(system)
    if engines is None:
        raise ConfigurationError(
            f"Unsupported platform for PDF conversion: {system}",
            suggestion="Run PDF conversion on Windows, macOS, or Linux.",
        )

    failures: list[_PdfEngineFailure] = []
    for engine in engines:
        if engine == "docx2pdf":
            failure = _convert_with_docx2pdf(
                filename, output_filename, output_dir, timeout
            )
        else:
            failure = _convert_with_libreoffice(
                filename, output_filename, output_dir, system, timeout
            )

        if failure is None:
            return output_filename
        failures.append(failure)

    summary = "; ".join(f"{f.engine}: {f.detail}" for f in failures)
    all_missing = all(f.missing for f in failures)

    if system == "Linux":
        if all_missing:
            raise ConfigurationError(
                f"PDF conversion on Linux requires LibreOffice ({summary}).",
                suggestion="Install LibreOffice and ensure 'libreoffice' or 'soffice' is on PATH.",
            )
        raise DocumentProcessingError(
            f"PDF conversion failed using LibreOffice ({summary}).",
            suggestion="Verify LibreOffice is installed, accessible, and can open the source document.",
        )

    if all_missing:
        raise ConfigurationError(
            f"PDF conversion requires LibreOffice or docx2pdf ({summary}).",
            suggestion="Install LibreOffice or docx2pdf (with Microsoft Word) to enable PDF export.",
        )

    raise DocumentProcessingError(
        f"PDF conversion failed ({summary}).",
        suggestion=(
            "Verify LibreOffice or Microsoft Word is installed, accessible, "
            "and the document is not locked."
        ),
    )


def core_get_paragraph_text(doc: DocumentType, paragraph_index: int) -> dict[str, Any]:
    """Get text and metadata from a specific paragraph.

    Args:
        doc: The Word document object.
        paragraph_index: Index of the paragraph.

    Returns:
        Dictionary with paragraph text and metadata.
    """
    if not 0 <= paragraph_index < len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range.")

    paragraph: Paragraph = doc.paragraphs[paragraph_index]

    return {
        "index": paragraph_index,
        "text": paragraph.text,
        "style": paragraph.style.name if paragraph.style else "Normal",
        "is_heading": (
            paragraph.style.name.startswith("Heading") if paragraph.style else False
        ),
    }


def _iter_searchable_elements(doc: DocumentType) -> Iterator[tuple[str, Any]]:
    """Yield (location_label, element) pairs for paragraphs and table cells."""
    for i, para in enumerate(doc.paragraphs):
        yield f"Paragraph {i}", para
    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                yield f"Table {t_idx}, Row {r_idx}, Cell {c_idx}", cell


def core_find_text(
    doc: DocumentType,
    text_to_find: str,
    match_case: bool = True,
    whole_word: bool = False,
) -> dict[str, Any]:
    """Find occurrences of specific text in a Word document with bounded output.

    Args:
        doc: The Word document object.
        text_to_find: Text to search for.
        match_case: If True, performs a case-sensitive search.
        whole_word: If True, matches whole words only.

    Returns:
        A dictionary with bounded search results and total match count.
    """
    if not text_to_find:
        raise ValueError("Search text cannot be empty")

    search_pattern = _create_search_pattern(text_to_find, match_case, whole_word)
    all_occurrences: list[dict[str, Any]] = []
    total_count = 0

    for location, element in _iter_searchable_elements(doc):
        remaining = MAX_FIND_TEXT_MATCHES - len(all_occurrences)
        found, count = _search_in_element(element, search_pattern, location, remaining)
        total_count += count
        all_occurrences.extend(found)

    return {
        "query": text_to_find,
        "match_case": match_case,
        "whole_word": whole_word,
        "occurrences": all_occurrences,
        "total_count": total_count,
        "truncated": total_count > len(all_occurrences),
    }


def _create_search_pattern(
    text_to_find: str, match_case: bool, whole_word: bool
) -> Pattern[str]:
    """Create a regex pattern for searching text."""
    pattern = re.escape(text_to_find)
    if whole_word:
        pattern = r"\b" + pattern + r"\b"

    flags = 0 if match_case else re.IGNORECASE
    return re.compile(pattern, flags)


def _search_in_element(
    element: Any,
    pattern: Pattern[str],
    location_prefix: str,
    max_collect: int,
) -> tuple[list[dict[str, Any]], int]:
    """Search for a pattern within an element, returning bounded match-centered hits and total count."""
    text: str = element.text
    if max_collect <= 0:
        return [], sum(1 for _ in pattern.finditer(text))
    occurrences: list[dict[str, Any]] = []
    count = 0
    for match in pattern.finditer(text):
        count += 1
        if len(occurrences) >= max_collect:
            continue
        start = max(0, match.start() - FIND_TEXT_CONTEXT_BEFORE)
        end = min(len(text), match.end() + FIND_TEXT_CONTEXT_AFTER)
        prefix = "..." if start > 0 else ""
        suffix = "..." if end < len(text) else ""
        context = f"{prefix}{text[start:end]}{suffix}"
        occurrences.append(
            {
                "location": location_prefix,
                "position": match.start(),
                "match": match.group(0),
                "context": context,
            }
        )
    return occurrences, count


def _heading_level(paragraph: Paragraph) -> int | None:
    """Return heading level (1-9) if paragraph has a Heading style, else None."""
    style_name = paragraph.style.name if paragraph.style else ""
    if style_name.startswith("Heading "):
        suffix = style_name.split(" ", 1)[1].strip()
        if suffix.isdigit():
            level = int(suffix)
            if 1 <= level <= 9:
                return level
    return None


def _find_section_bounds(
    paragraphs: list[Paragraph], section_heading: str
) -> tuple[int, int] | None:
    """Return (start_idx, end_idx) for the matching heading section, or None."""
    needle = section_heading.strip().lower()
    if not needle:
        return None

    total = len(paragraphs)
    for idx, para in enumerate(paragraphs):
        lvl = _heading_level(para)
        if lvl is not None and needle in para.text.lower():
            for end_idx in range(idx + 1, total):
                next_lvl = _heading_level(paragraphs[end_idx])
                if next_lvl is not None and next_lvl <= lvl:
                    return idx, end_idx
            return idx, total
    return None


def core_read_range(
    doc: DocumentType,
    start_index: int = 0,
    end_index: int | None = None,
    section_heading: str | None = None,
    max_chars: int = 4000,
) -> dict[str, Any]:
    """Read a context-bounded range of paragraphs by index or heading section."""
    paragraphs = doc.paragraphs
    total = len(paragraphs)
    char_budget = min(max(1, int(max_chars)), MAX_READ_RANGE_CHARS)
    section_found: bool | None = None

    if section_heading is not None:
        bounds = _find_section_bounds(paragraphs, section_heading)
        if bounds is None:
            section_found = False
            slice_start, slice_end = 0, 0
        else:
            section_found = True
            sec_start, sec_end = bounds
            slice_start = max(sec_start, start_index)
            slice_end = sec_end if end_index is None else min(sec_end, end_index + 1)
    else:
        slice_start = max(0, start_index)
        slice_end = total if end_index is None else min(total, end_index + 1)

    collected: list[dict[str, Any]] = []
    used_chars = 0
    truncated = False
    next_index: int | None = None

    for idx in range(slice_start, max(slice_start, slice_end)):
        para = paragraphs[idx]
        text = para.text
        style_name = para.style.name if para.style else "Normal"
        oversized_first = not collected and len(text) > char_budget
        if collected and used_chars + len(text) > char_budget:
            truncated = True
            next_index = idx
            break
        entry_text = text[:char_budget] + "..." if oversized_first else text
        used_chars += len(entry_text)
        collected.append({"index": idx, "text": entry_text, "style": style_name})
        if oversized_first:
            truncated = True
            next_index = idx + 1 if idx + 1 < slice_end else None
            break

    result: dict[str, Any] = {
        "paragraphs": collected,
        "total_paragraphs": total,
        "returned_count": len(collected),
        "truncated": truncated,
        "next_index": next_index,
    }
    if section_found is not None:
        result["section_found"] = section_found
    return result
