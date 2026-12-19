"""Centralized domain validators for Word document parameters.

Provides finite numeric range checks and non-empty string validators that raise
``ValidationError`` with actionable recovery suggestions before any document
mutation or disk write occurs.
"""

from __future__ import annotations

import math
from typing import Any

from word_mcp.exception.exception_core import ValidationError


MIN_FONT_SIZE_PT: float = 1.0
MAX_FONT_SIZE_PT: float = 1638.0

MIN_LINE_SPACING: float = 0.1
MAX_LINE_SPACING: float = 132.0

MIN_SPACE_AFTER_PT: float = 0.0
MAX_SPACE_AFTER_PT: float = 1584.0

MIN_MARGIN_CM: float = 0.0
MAX_MARGIN_CM: float = 25.0
VALID_MARGIN_KEYS: frozenset[str] = frozenset({"top", "bottom", "left", "right"})

MIN_IMAGE_WIDTH_INCHES: float = 0.01
MAX_IMAGE_WIDTH_INCHES: float = 22.0


def _validate_finite_number(
    value: Any,
    param_name: str,
    *,
    min_value: float,
    max_value: float,
    unit: str = "",
) -> float:
    """Validate that value is a finite number within [min_value, max_value]."""
    unit_suffix = f" {unit}" if unit else ""
    range_desc = f"[{min_value}, {max_value}]{unit_suffix}"

    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValidationError(
            f"Parameter '{param_name}' must be a finite number, got {value!r}.",
            suggestion=f"Provide a finite numeric value for '{param_name}' in range {range_desc}.",
            details={"param": param_name},
        )

    numeric = float(value)
    if not math.isfinite(numeric):
        raise ValidationError(
            f"Parameter '{param_name}' must be a finite number, got {value!r}.",
            suggestion=f"Provide a finite numeric value for '{param_name}' in range {range_desc}.",
            details={"param": param_name},
        )

    if numeric < min_value or numeric > max_value:
        raise ValidationError(
            f"Parameter '{param_name}' must be between {min_value} and {max_value}{unit_suffix}, got {value!r}.",
            suggestion=f"Provide a value for '{param_name}' in range {range_desc}.",
            details={"param": param_name},
        )

    return numeric


def validate_font_size(value: Any, *, param_name: str = "font_size") -> float:
    """Validate font size in points within Microsoft Word practical bounds."""
    return _validate_finite_number(
        value,
        param_name,
        min_value=MIN_FONT_SIZE_PT,
        max_value=MAX_FONT_SIZE_PT,
        unit="pt",
    )


def validate_line_spacing(value: Any, *, param_name: str = "line_spacing") -> float:
    """Validate paragraph line spacing multiplier within practical Word bounds."""
    return _validate_finite_number(
        value,
        param_name,
        min_value=MIN_LINE_SPACING,
        max_value=MAX_LINE_SPACING,
    )


def validate_space_after(value: Any, *, param_name: str = "space_after") -> float:
    """Validate paragraph space-after in points (non-negative, finite)."""
    return _validate_finite_number(
        value,
        param_name,
        min_value=MIN_SPACE_AFTER_PT,
        max_value=MAX_SPACE_AFTER_PT,
        unit="pt",
    )


def validate_margins(margins: Any, *, param_name: str = "margins") -> dict[str, float]:
    """Validate a page margins dictionary (in centimeters) with explicit bounds."""
    if not isinstance(margins, dict):
        raise ValidationError(
            f"Parameter '{param_name}' must be a dictionary of margin values in cm.",
            suggestion=(
                "Provide a dictionary with keys from 'top', 'bottom', 'left', 'right' "
                f"and values in range [{MIN_MARGIN_CM}, {MAX_MARGIN_CM}] cm."
            ),
            details={"param": param_name},
        )

    validated: dict[str, float] = {}
    for key, val in margins.items():
        if key not in VALID_MARGIN_KEYS:
            valid_keys = ", ".join(sorted(VALID_MARGIN_KEYS))
            raise ValidationError(
                f"Unknown margin key '{key}' in '{param_name}'. Valid keys: {valid_keys}.",
                suggestion=f"Use only valid margin keys ({valid_keys}) with values in [{MIN_MARGIN_CM}, {MAX_MARGIN_CM}] cm.",
                details={"param": f"{param_name}.{key}"},
            )
        validated[key] = _validate_finite_number(
            val,
            f"{param_name}.{key}",
            min_value=MIN_MARGIN_CM,
            max_value=MAX_MARGIN_CM,
            unit="cm",
        )
    return validated


def validate_image_width(value: Any, *, param_name: str = "width") -> float:
    """Validate image width in inches within positive finite Word page bounds."""
    return _validate_finite_number(
        value,
        param_name,
        min_value=MIN_IMAGE_WIDTH_INCHES,
        max_value=MAX_IMAGE_WIDTH_INCHES,
        unit="inches",
    )


def validate_non_empty_str(
    value: Any,
    param_name: str,
    *,
    suggestion: str | None = None,
) -> str:
    """Validate that value is a string containing non-whitespace characters."""
    if not isinstance(value, str) or not value.strip():
        raise ValidationError(
            f"Parameter '{param_name}' must be a non-empty string.",
            suggestion=suggestion
            or f"Provide a non-empty, non-whitespace string for '{param_name}'.",
            details={"param": param_name},
        )
    return value.strip()


def validate_non_empty_str_list(
    values: Any,
    param_name: str,
    *,
    empty_message: str | None = None,
    suggestion: str | None = None,
) -> list[str]:
    """Validate a non-empty list of non-empty strings after stripping whitespace."""
    if not isinstance(values, list) or not values:
        raise ValidationError(
            empty_message or f"Parameter '{param_name}' must be a non-empty list.",
            suggestion=suggestion
            or f"Provide a non-empty list of non-empty strings for '{param_name}'.",
            details={"param": param_name},
        )
    cleaned: list[str] = []
    for idx, item in enumerate(values):
        cleaned.append(
            validate_non_empty_str(
                item,
                f"{param_name}[{idx}]",
                suggestion=suggestion
                or f"Ensure every item in '{param_name}' is a non-empty string.",
            )
        )
    return cleaned
