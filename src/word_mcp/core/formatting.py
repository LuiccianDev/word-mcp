"""Formatting-related core operations for Word Document Server.

This module provides functions for formatting text, paragraphs, and other
elements within Word documents.
"""

from dataclasses import dataclass
from typing import Any

from docx.document import Document as DocumentType
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from word_mcp.core.styles import DEFAULT_SETTINGS


@dataclass(frozen=True)
class RunStyle:
    """Immutable font and emphasis properties applied to a document run."""

    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    font_name: str | None = None
    font_size: Any = None
    color_rgb: RGBColor | None = None


@dataclass(frozen=True)
class RunSnapshot:
    """Captured text and styling of an existing paragraph run."""

    text: str
    style: RunStyle


def _resolve_color(color: str) -> tuple[RGBColor, str]:
    lower = color.lower()
    if lower in DEFAULT_SETTINGS.colors:
        return DEFAULT_SETTINGS.colors[lower], lower
    try:
        return RGBColor.from_string(color.lstrip("#")), color
    except (ValueError, AttributeError):
        return RGBColor(0, 0, 0), "default (black)"


def _apply_run_style(target_run: Any, style: RunStyle) -> None:
    """Apply all non-None style attributes from a RunStyle to target_run."""
    if style.bold is not None:
        target_run.bold = style.bold
    if style.italic is not None:
        target_run.italic = style.italic
    if style.underline is not None:
        target_run.underline = style.underline
    if style.font_name is not None:
        target_run.font.name = style.font_name
    if style.font_size is not None:
        target_run.font.size = style.font_size
    if style.color_rgb is not None:
        target_run.font.color.rgb = style.color_rgb


def _capture_run_snapshots(paragraph: Any, fallback_text: str) -> list[RunSnapshot]:
    """Capture text and base styling for each non-empty run in paragraph."""
    snapshots: list[RunSnapshot] = []
    for run in paragraph.runs:
        if not run.text:
            continue
        style = RunStyle(
            bold=run.bold,
            italic=run.italic,
            underline=run.underline,
            font_name=run.font.name if run.font else None,
            font_size=run.font.size if run.font else None,
            color_rgb=run.font.color.rgb if run.font and run.font.color else None,
        )
        snapshots.append(RunSnapshot(text=run.text, style=style))

    if not snapshots and fallback_text:
        snapshots.append(RunSnapshot(text=fallback_text, style=RunStyle()))
    return snapshots


def _build_override_style(
    bold: bool | None,
    italic: bool | None,
    underline: bool | None,
    color: str | None,
    font_size: int | None,
    font_name: str | None,
) -> tuple[RunStyle, dict[str, Any]]:
    """Build the override RunStyle and the formatting_applied summary dictionary."""
    formatting_applied: dict[str, Any] = {}
    if bold is not None:
        formatting_applied["bold"] = bold
    if italic is not None:
        formatting_applied["italic"] = italic
    if underline is not None:
        formatting_applied["underline"] = underline

    resolved_rgb: RGBColor | None = None
    if color:
        resolved_rgb, color_label = _resolve_color(color)
        formatting_applied["color"] = color_label
    if font_size is not None:
        formatting_applied["font_size"] = font_size
    if font_name:
        formatting_applied["font_name"] = font_name

    override = RunStyle(
        bold=bold,
        italic=italic,
        underline=underline,
        font_name=font_name,
        font_size=Pt(font_size) if font_size is not None else None,
        color_rgb=resolved_rgb,
    )
    return override, formatting_applied


def _segment_run_text(
    run_text: str, run_start: int, start_pos: int, end_pos: int
) -> list[tuple[str, bool]]:
    """Split a run's text into (segment, in_target_range) slices."""
    run_end = run_start + len(run_text)
    segments: list[tuple[str, bool]] = []

    prefix_end = min(run_end, start_pos)
    if prefix_end > run_start:
        segments.append((run_text[: prefix_end - run_start], False))

    overlap_start = max(run_start, start_pos)
    overlap_end = min(run_end, end_pos)
    if overlap_start < overlap_end:
        segments.append(
            (run_text[overlap_start - run_start : overlap_end - run_start], True)
        )

    suffix_start = max(run_start, end_pos)
    if run_end > suffix_start:
        segments.append((run_text[suffix_start - run_start :], False))

    return segments


def core_format_text(
    doc: DocumentType,
    paragraph_index: int,
    start_pos: int,
    end_pos: int,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    color: str | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
) -> dict[str, Any]:
    """Format a specific range of text within a paragraph without dropping sibling styling."""
    if paragraph_index < 0 or paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} is out of range.")

    paragraph = doc.paragraphs[paragraph_index]
    text = paragraph.text

    if start_pos < 0 or end_pos > len(text) or start_pos >= end_pos:
        raise ValueError(
            f"Invalid text positions: {start_pos}-{end_pos} for text of length {len(text)}"
        )

    target_text = text[start_pos:end_pos]
    snapshots = _capture_run_snapshots(paragraph, text)

    for r_el in list(paragraph._p.findall(qn("w:r"))):
        paragraph._p.remove(r_el)

    override_style, formatting_applied = _build_override_style(
        bold, italic, underline, color, font_size, font_name
    )

    cursor = 0
    for snapshot in snapshots:
        segments = _segment_run_text(snapshot.text, cursor, start_pos, end_pos)
        for seg_text, in_target in segments:
            new_run = paragraph.add_run(seg_text)
            _apply_run_style(new_run, snapshot.style)
            if in_target:
                _apply_run_style(new_run, override_style)
        cursor += len(snapshot.text)

    return {
        "paragraph_index": paragraph_index,
        "text_formatted": target_text,
        "formatting_applied": formatting_applied,
    }
