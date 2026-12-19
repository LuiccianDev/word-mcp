"""
Validation functions for the Word Document Server.

This package contains declarative boundary rules and validators for document tools.
"""

from word_mcp.validation.document_validators import (
    PathAccess,
    PathRule,
    tool_boundary,
    validate_docx_create,
    validate_docx_read,
    validate_docx_write,
    validate_file_read,
    validate_file_write,
    validate_path,
)
from word_mcp.validation.domain_validators import (
    MAX_FONT_SIZE_PT,
    MAX_IMAGE_WIDTH_INCHES,
    MAX_LINE_SPACING,
    MAX_MARGIN_CM,
    MAX_SPACE_AFTER_PT,
    MIN_FONT_SIZE_PT,
    MIN_IMAGE_WIDTH_INCHES,
    MIN_LINE_SPACING,
    MIN_MARGIN_CM,
    MIN_SPACE_AFTER_PT,
    validate_font_size,
    validate_image_width,
    validate_line_spacing,
    validate_margins,
    validate_non_empty_str,
    validate_non_empty_str_list,
    validate_space_after,
)


__all__ = [
    "MAX_FONT_SIZE_PT",
    "MAX_IMAGE_WIDTH_INCHES",
    "MAX_LINE_SPACING",
    "MAX_MARGIN_CM",
    "MAX_SPACE_AFTER_PT",
    "MIN_FONT_SIZE_PT",
    "MIN_IMAGE_WIDTH_INCHES",
    "MIN_LINE_SPACING",
    "MIN_MARGIN_CM",
    "MIN_SPACE_AFTER_PT",
    "PathAccess",
    "PathRule",
    "tool_boundary",
    "validate_docx_create",
    "validate_docx_read",
    "validate_docx_write",
    "validate_file_read",
    "validate_file_write",
    "validate_font_size",
    "validate_image_width",
    "validate_line_spacing",
    "validate_margins",
    "validate_non_empty_str",
    "validate_non_empty_str_list",
    "validate_path",
    "validate_space_after",
]
