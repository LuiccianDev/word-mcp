"""
Core document operations for Word Document Server.

This module provides functionality for document lifecycle management,
including creation, copying, merging, and conversion.
"""

import contextlib
import ntpath
import os
import platform
import re
import shutil
import subprocess
import tempfile
from collections.abc import Iterator
from pathlib import Path
from re import Pattern
from typing import Any

from docx import Document
from docx.document import Document as DocumentType
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from word_mcp.core.content import validate_paragraph_index
from word_mcp.core.document_context import atomic_write_target, document_context
from word_mcp.core.styles import (
    DEFAULT_SETTINGS,
    StyleSettings,
    copy_run_formatting,
    ensure_heading_style,
    ensure_table_style,
)
from word_mcp.core.tables import copy_table
from word_mcp.exception import (
    ConfigurationError,
    DocumentProcessingError,
    FileOperationError,
)
from word_mcp.utils.document_utils import (
    build_paragraph_style_map,
    ensure_docx_extension,
    iter_unique_table_cells,
    resolve_paragraph_style_name,
)
from word_mcp.validation.document_validators import PathAccess, validate_path


MAX_FIND_TEXT_MATCHES = 100
FIND_TEXT_CONTEXT_BEFORE = 40
FIND_TEXT_CONTEXT_AFTER = 60
MAX_READ_RANGE_CHARS = 50_000
PDF_CONVERSION_TIMEOUT_SECONDS = 60

_MACOS_WORD_APPLESCRIPT = """\
on run argv
    set inputPath to POSIX file (item 1 of argv)
    set outputPath to (POSIX file (item 2 of argv)) as text
    tell application "Microsoft Word"
        open inputPath
        set activeDoc to active document
        try
            save as activeDoc file name outputPath file format format PDF
        on error errMsg number errNum
            try
                close activeDoc saving no
            end try
            error errMsg number errNum
        end try
        close activeDoc saving no
    end tell
end run
"""

_WINDOWS_WORD_POWERSHELL_SCRIPT = """\
$ErrorActionPreference = 'Stop'
$inputPath = $env:WORD_MCP_PDF_INPUT
$outputPath = $env:WORD_MCP_PDF_OUTPUT
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($inputPath, $false, $true)
    $doc.SaveAs([ref]$outputPath, [ref]17)
} finally {
    if ($null -ne $doc) {
        try { $doc.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($null -ne $word) {
        try { $word.Quit($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""
_QN_W_R = qn("w:r")
_QN_W_HYPERLINK = qn("w:hyperlink")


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

    if destination_filename is not None:
        raw_dest = destination_filename
    else:
        base, ext = os.path.splitext(source_filename)
        raw_dest = f"{base}_copy{ext}"

    validated_dest = str(
        validate_path(
            raw_dest,
            PathAccess.DOCX_CREATE,
            param_name="destination_filename",
            default_ext=".docx",
        )
    )

    with atomic_write_target(validated_dest) as tmp_path:
        shutil.copy2(source_filename, str(tmp_path))
    return validated_dest


def _build_target_paragraph_style_ids(doc: DocumentType) -> dict[str, str | None]:
    """Build a style-name-to-styleId map for paragraph styles in a target document."""
    target_style_ids: dict[str, str | None] = {}
    styles = doc.styles
    if styles is None:
        return target_style_ids

    default_style = styles.default(WD_STYLE_TYPE.PARAGRAPH)
    default_style_id = default_style.style_id if default_style is not None else None

    for style in styles:
        if style.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        style_name = style.name
        style_id = style.style_id
        if style_name and style_id:
            target_style_ids[style_name] = (
                None if style_id == default_style_id else style_id
            )
    return target_style_ids


def _copy_paragraph_preserving_runs(
    paragraph: Paragraph,
    target_doc: DocumentType,
    source_style_map: dict[str, str] | None = None,
    source_default_style: str = "Normal",
    target_style_ids: dict[str, str | None] | None = None,
) -> None:
    """Copy a paragraph into target_doc while preserving individual run formatting."""
    has_child_runs = any(
        child.tag in (_QN_W_R, _QN_W_HYPERLINK) for child in paragraph._p
    )
    if not has_child_runs:
        new_paragraph = target_doc.add_paragraph(paragraph.text)
    else:
        new_paragraph = target_doc.add_paragraph()
        for child in paragraph._p:
            if child.tag == _QN_W_R:
                src_run = Run(child, paragraph)
                new_run = new_paragraph.add_run(src_run.text)
                copy_run_formatting(src_run, new_run)
            elif child.tag == _QN_W_HYPERLINK:
                for h_child in child:
                    if h_child.tag == _QN_W_R:
                        src_run = Run(h_child, paragraph)
                        new_run = new_paragraph.add_run(src_run.text)
                        copy_run_formatting(src_run, new_run)

    if source_style_map is not None and target_style_ids is not None:
        style_name = resolve_paragraph_style_name(
            paragraph, source_style_map, source_default_style
        )
        if style_name in target_style_ids:
            target_style_id = target_style_ids[style_name]
            if target_style_id is not None:
                new_paragraph._p.style = target_style_id
    else:
        try:
            para_style = paragraph.style
            if para_style and para_style.name and para_style.name in target_doc.styles:
                new_paragraph.style = para_style.name
        except (KeyError, AttributeError):
            pass
    alignment = paragraph.paragraph_format.alignment
    if alignment is not None:
        new_paragraph.paragraph_format.alignment = alignment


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
    target_style_ids = _build_target_paragraph_style_ids(target_doc)

    for i, filename in enumerate(source_filenames):
        doc_filename = ensure_docx_extension(filename)
        with document_context(doc_filename, mode="read") as source_doc:
            if add_page_breaks and i > 0:
                target_doc.add_page_break()

            source_style_map, source_default_style = build_paragraph_style_map(
                source_doc
            )
            para_map = {id(p._p): p for p in source_doc.paragraphs}
            table_map = {id(t._tbl): t for t in source_doc.tables}
            for child in source_doc.element.body:
                cid = id(child)
                if cid in para_map:
                    _copy_paragraph_preserving_runs(
                        para_map[cid],
                        target_doc,
                        source_style_map=source_style_map,
                        source_default_style=source_default_style,
                        target_style_ids=target_style_ids,
                    )
                elif cid in table_map:
                    copy_table(table_map[cid], target_doc)

    with atomic_write_target(target_filename) as tmp_path:
        target_doc.save(str(tmp_path))
    return target_filename


def _libreoffice_candidates(system: str) -> list[str]:
    """Return ordered LibreOffice executable candidates for the given OS."""
    if system == "Linux":
        candidates = ["libreoffice", "soffice"]
    elif system == "Darwin":
        candidates = [
            "soffice",
            "libreoffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        ]
    elif system == "Windows":
        program_files = os.environ.get("PROGRAMFILES") or r"C:\Program Files"
        program_files_x86 = (
            os.environ.get("PROGRAMFILES(X86)") or r"C:\Program Files (x86)"
        )
        candidates = [
            "soffice",
            "soffice.exe",
            "libreoffice",
            ntpath.join(program_files, "LibreOffice", "program", "soffice.exe"),
            ntpath.join(program_files_x86, "LibreOffice", "program", "soffice.exe"),
        ]
    else:
        return []
    return list(dict.fromkeys(candidates))


def _format_subprocess_error(exc: Exception) -> str:
    """Return a concise, single-line summary of a subprocess exception."""
    if isinstance(exc, subprocess.CalledProcessError):
        output = (exc.stderr or exc.stdout or "").strip()
        if output:
            return f"exit code {exc.returncode}: {output[:500]}"
        return f"exit code {exc.returncode}"
    if isinstance(exc, subprocess.TimeoutExpired):
        return f"timed out after {exc.timeout}s"
    return str(exc)


def _is_missing_word_error(system: str, exc: Exception) -> bool:
    """Heuristically detect whether a native bridge error indicates Word is absent."""
    if isinstance(exc, FileNotFoundError):
        return True
    if not isinstance(exc, subprocess.CalledProcessError):
        return False
    combined = f"{exc.stderr or ''}\n{exc.stdout or ''}".lower()
    if system == "Darwin":
        return any(
            marker in combined
            for marker in (
                'can\'t get application "microsoft word"',
                "unable to find application",
                "(-1728)",
                "(-2700)",
                "application isn't running",
            )
        )
    if system == "Windows":
        return any(
            marker in combined
            for marker in (
                "0x80040154",
                "regdb_e_classnotreg",
                "retrieving the com class factory",
                "cannot load com type word.application",
                "class not registered",
            )
        )
    return False


def _convert_with_libreoffice(
    filename: str,
    output_filename: str,
    output_dir: str,
    system: str,
) -> tuple[bool, bool, Exception | None]:
    """Attempt PDF conversion using LibreOffice headless with atomic staging.

    Returns:
        Tuple of ``(succeeded, binary_found, last_error)``.
    """
    binary_found = False
    last_error: Exception | None = None

    for cmd_name in _libreoffice_candidates(system):
        try:
            staging_parent = output_dir if os.path.isdir(output_dir) else None
            with tempfile.TemporaryDirectory(
                dir=staging_parent, prefix=".word_mcp_pdf_"
            ) as staging_dir:
                cmd = [
                    cmd_name,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    staging_dir,
                    filename,
                ]
                subprocess.run(
                    cmd,
                    capture_output=True,
                    text=True,
                    timeout=PDF_CONVERSION_TIMEOUT_SECONDS,
                    check=True,
                    shell=False,
                )

                base_name = os.path.basename(filename)
                pdf_base_name = os.path.splitext(base_name)[0] + ".pdf"
                staged_pdf = os.path.join(staging_dir, pdf_base_name)

                if not os.path.isfile(staged_pdf):
                    raise subprocess.SubprocessError(
                        "LibreOffice exited cleanly without producing a PDF output file."
                    )

                with atomic_write_target(output_filename) as tmp_path:
                    shutil.copy2(staged_pdf, str(tmp_path))
            return True, True, None
        except FileNotFoundError as exc:
            last_error = exc
            continue
        except subprocess.SubprocessError as exc:
            binary_found = True
            last_error = exc
            continue

    return False, binary_found, last_error


def _convert_with_macos_word(
    filename: str,
    output_filename: str,
    output_dir: str,
) -> None:
    """Convert a Word document to PDF on macOS via an isolated osascript subprocess."""
    with tempfile.TemporaryDirectory(
        dir=output_dir, prefix=".word_mcp_pdf_"
    ) as staging_dir:
        staged_pdf = os.path.join(staging_dir, "output.pdf")
        cmd = [
            "osascript",
            "-e",
            _MACOS_WORD_APPLESCRIPT,
            "--",
            filename,
            staged_pdf,
        ]
        subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=PDF_CONVERSION_TIMEOUT_SECONDS,
            check=True,
            shell=False,
        )
        if not os.path.isfile(staged_pdf):
            raise subprocess.SubprocessError(
                "Microsoft Word exited cleanly without producing a PDF output file."
            )
        os.replace(staged_pdf, output_filename)


def _convert_with_windows_word(
    filename: str,
    output_filename: str,
    output_dir: str,
) -> None:
    """Convert a Word document to PDF on Windows via an isolated PowerShell COM subprocess."""
    last_error: Exception | None = None
    for shell_bin in ("powershell", "pwsh"):
        try:
            with tempfile.TemporaryDirectory(
                dir=output_dir, prefix=".word_mcp_pdf_"
            ) as staging_dir:
                staged_pdf = os.path.join(staging_dir, "output.pdf")
                env = os.environ.copy()
                env["WORD_MCP_PDF_INPUT"] = filename
                env["WORD_MCP_PDF_OUTPUT"] = staged_pdf
                cmd = [
                    shell_bin,
                    "-NoProfile",
                    "-NonInteractive",
                    "-Command",
                    _WINDOWS_WORD_POWERSHELL_SCRIPT,
                ]
                subprocess.run(
                    cmd,
                    capture_output=True,
                    text=True,
                    timeout=PDF_CONVERSION_TIMEOUT_SECONDS,
                    check=True,
                    shell=False,
                    env=env,
                )
                if not os.path.isfile(staged_pdf):
                    raise subprocess.SubprocessError(
                        "Microsoft Word exited cleanly without producing a PDF output file."
                    )
                os.replace(staged_pdf, output_filename)
            return
        except FileNotFoundError as exc:
            last_error = exc
            continue

    if last_error is not None:
        raise last_error


def core_convert_to_pdf(filename: str, output_filename: str | None = None) -> str:
    """Convert a Word document to PDF using LibreOffice headless or isolated native bridges."""
    filename = os.path.abspath(filename)
    if not output_filename:
        base_name, _ = os.path.splitext(filename)
        output_filename = f"{base_name}.pdf"
    elif not output_filename.lower().endswith(".pdf"):
        output_filename = f"{output_filename}.pdf"

    if not os.path.isabs(output_filename):
        output_filename = os.path.abspath(output_filename)

    output_dir = os.path.dirname(output_filename) or os.path.abspath(".")
    system = platform.system()
    if system not in {"Linux", "Darwin", "Windows"}:
        raise ConfigurationError(
            f"Unsupported platform for PDF conversion: {system}",
            suggestion="Run PDF conversion on Linux, macOS, or Windows.",
        )

    lo_ok, lo_found, lo_error = _convert_with_libreoffice(
        filename, output_filename, output_dir, system
    )
    if lo_ok:
        return output_filename

    if system == "Linux":
        if not lo_found:
            raise ConfigurationError(
                "LibreOffice is required for PDF conversion on Linux.",
                suggestion=(
                    "Install LibreOffice (for example, `sudo apt install libreoffice` "
                    "or `sudo dnf install libreoffice`) and ensure `libreoffice` or "
                    "`soffice` is available on PATH."
                ),
            ) from lo_error
        raise DocumentProcessingError(
            f"PDF conversion with LibreOffice failed: {_format_subprocess_error(lo_error) if lo_error else 'unknown error'}",
            suggestion="Verify the source document is valid and LibreOffice can run headless.",
        ) from lo_error

    try:
        if system == "Darwin":
            _convert_with_macos_word(filename, output_filename, output_dir)
        else:
            _convert_with_windows_word(filename, output_filename, output_dir)
        return output_filename
    except (subprocess.SubprocessError, FileNotFoundError, OSError) as exc:
        if not lo_found and _is_missing_word_error(system, exc):
            raise ConfigurationError(
                f"PDF conversion on {system} requires LibreOffice or Microsoft Word.",
                suggestion=(
                    "Install LibreOffice (recommended) or ensure Microsoft Word is "
                    "installed and accessible."
                ),
            ) from exc

        lo_detail = _format_subprocess_error(lo_error) if lo_error else "not available"
        fallback_detail = _format_subprocess_error(exc)
        raise DocumentProcessingError(
            f"PDF conversion failed. LibreOffice error: {lo_detail}. "
            f"Native Word fallback error: {fallback_detail}.",
            suggestion=(
                "Verify LibreOffice or Microsoft Word is installed, the document is "
                "not locked, and retry."
            ),
        ) from exc


def core_get_paragraph_text(doc: DocumentType, paragraph_index: int) -> dict[str, Any]:
    """Get text and metadata from a specific paragraph.

    Args:
        doc: The Word document object.
        paragraph_index: Index of the paragraph.

    Returns:
        Dictionary with paragraph text and metadata.
    """
    paragraph: Paragraph = validate_paragraph_index(doc, paragraph_index)
    para_style = paragraph.style
    style_name = para_style.name if para_style and para_style.name else "Normal"

    return {
        "index": paragraph_index,
        "text": paragraph.text,
        "style": style_name,
        "is_heading": style_name.startswith("Heading"),
    }


def _iter_searchable_elements(doc: DocumentType) -> Iterator[tuple[str, Any]]:
    """Yield (location_label, element) pairs for paragraphs and table cells."""
    for i, para in enumerate(doc.paragraphs):
        yield f"Paragraph {i}", para
    for t_idx, table in enumerate(doc.tables):
        for r_idx, c_idx, cell in iter_unique_table_cells(table):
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


def _heading_level(
    paragraph: Paragraph,
    style_map: dict[str, str] | None = None,
    default_style_name: str = "Normal",
) -> int | None:
    """Return heading level (1-9) if paragraph has a Heading style, else None."""
    if style_map is not None:
        style_name = resolve_paragraph_style_name(
            paragraph, style_map, default_style_name
        )
    else:
        para_style = paragraph.style
        style_name = para_style.name if para_style and para_style.name else ""
    if style_name.startswith("Heading "):
        suffix = style_name.split(" ", 1)[1].strip()
        if suffix.isdigit():
            level = int(suffix)
            if 1 <= level <= 9:
                return level
    return None


def _find_section_bounds(
    paragraphs: list[Paragraph],
    section_heading: str,
    style_map: dict[str, str] | None = None,
    default_style_name: str = "Normal",
) -> tuple[int, int] | None:
    """Return (start_idx, end_idx) for the matching heading section, or None."""
    needle = section_heading.strip().lower()
    if not needle:
        return None

    total = len(paragraphs)
    for idx, para in enumerate(paragraphs):
        lvl = _heading_level(para, style_map, default_style_name)
        if lvl is not None and needle in para.text.lower():
            for end_idx in range(idx + 1, total):
                next_lvl = _heading_level(
                    paragraphs[end_idx], style_map, default_style_name
                )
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
    style_map, default_style_name = build_paragraph_style_map(doc)
    section_found: bool | None = None

    if section_heading is not None:
        bounds = _find_section_bounds(
            paragraphs,
            section_heading,
            style_map=style_map,
            default_style_name=default_style_name,
        )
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
        style_name = resolve_paragraph_style_name(para, style_map, default_style_name)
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
