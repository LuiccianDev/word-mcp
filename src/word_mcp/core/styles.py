"""
Style-related functionality for Word Document Server.

This module provides utilities for managing and applying styles in Word documents,
including creating custom styles, ensuring default styles exist, and applying
consistent formatting.
"""

# Standard library imports
import logging
import re
from enum import Enum
from typing import Any, Dict, Optional, Union

# Third-party imports
from docx.document import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Length, Pt, RGBColor

from word_mcp.exception import ValidationError


logger = logging.getLogger(__name__)
HEX_COLOR_RE = re.compile(r"\A[0-9A-Fa-f]{6}\Z")


class StyleType(str, Enum):
    """Supported style types for document elements."""

    PARAGRAPH = "paragraph"
    CHARACTER = "character"
    TABLE = "table"
    NUMBERING = "numbering"


class StyleSettings:
    """Configuration for document styles and default values."""

    def __init__(
        self,
        font_name: str = "Calibri",
        font_size: Union[int, Length] = Pt(11),
        heading_sizes: Optional[Dict[int, Length]] = None,
        colors: Optional[Dict[str, RGBColor]] = None,
        default_color: RGBColor = RGBColor(0, 0, 0),
    ):
        self.font_name = font_name
        self.font_size = font_size
        self.default_color = default_color

        # Default heading sizes mapping level -> size
        self.heading_sizes: Dict[int, Length] = {
            1: Pt(16),
            2: Pt(14),
            3: Pt(12),
            4: Pt(12),
            5: Pt(12),
            6: Pt(12),
            7: Pt(12),
            8: Pt(12),
            9: Pt(12),
        }
        if heading_sizes:
            self.heading_sizes.update(heading_sizes)

        # Extensible color map
        self.colors = {
            "red": RGBColor(255, 0, 0),
            "blue": RGBColor(0, 0, 255),
            "green": RGBColor(0, 128, 0),
            "yellow": RGBColor(255, 255, 0),
            "black": RGBColor(0, 0, 0),
            "gray": RGBColor(128, 128, 128),
            "white": RGBColor(255, 255, 255),
            "purple": RGBColor(128, 0, 128),
            "orange": RGBColor(255, 165, 0),
        }
        if colors:
            self.colors.update(colors)

    def get_heading_size(self, level: int) -> Length:
        """Get the font size for a specific heading level."""
        return self.heading_sizes.get(level, self.heading_sizes.get(3, Pt(12)))

    def parse_color(self, value: Any) -> RGBColor:
        """Parse color value to RGBColor using the defined color map or 6-digit hex."""
        if value is None:
            return self.default_color
        if isinstance(value, RGBColor):
            return value
        if isinstance(value, str):
            cleaned = value.strip()
            color_lower = cleaned.lower()
            if color_lower in self.colors:
                return self.colors[color_lower]
            hex_candidate = cleaned[1:] if cleaned.startswith("#") else cleaned
            if HEX_COLOR_RE.match(hex_candidate):
                return RGBColor.from_string(hex_candidate.upper())
        valid_names = ", ".join(sorted(self.colors))
        raise ValidationError(
            f"Invalid color {value!r}. Expected a named color ({valid_names}) "
            "or a 6-digit hex color (e.g., '#FF0000' or 'FF0000')."
        )


# Global default settings
DEFAULT_SETTINGS = StyleSettings()


class FontProperties:
    """Model for font-related style properties."""

    def __init__(
        self,
        name: Optional[str] = None,
        size: Optional[Union[int, float, Length]] = None,
        bold: bool = False,
        italic: bool = False,
        color: Optional[Union[str, RGBColor]] = None,
        settings: StyleSettings = DEFAULT_SETTINGS,
    ):
        self.name = name or settings.font_name
        if size is None:
            resolved_size: Union[int, Length] = settings.font_size
        elif isinstance(size, Length):
            resolved_size = size
        else:
            resolved_size = Pt(size)
        self.size = resolved_size
        self.bold = bold
        self.italic = italic
        self.color = settings.parse_color(color)


def copy_run_formatting(source_run: Any, target_run: Any) -> None:
    """Copy basic character formatting from source_run to target_run."""
    target_run.bold = source_run.bold
    target_run.italic = source_run.italic
    target_run.underline = source_run.underline
    if source_run.font:
        if source_run.font.name:
            target_run.font.name = source_run.font.name
        if source_run.font.size:
            target_run.font.size = source_run.font.size
        if source_run.font.color and source_run.font.color.rgb:
            target_run.font.color.rgb = source_run.font.color.rgb


class ParagraphProperties:
    """Model for paragraph-related style properties."""

    def __init__(
        self,
        alignment: Optional[int] = None,
        spacing: Optional[float] = None,
        space_before: Optional[Length] = None,
        space_after: Optional[Length] = None,
    ):
        self.alignment = alignment
        self.spacing = spacing
        self.space_before = space_before
        self.space_after = space_after


def ensure_heading_style(
    doc: Document,
    settings: StyleSettings = DEFAULT_SETTINGS,
    level: int | None = None,
    overwrite_existing: bool = True,
) -> None:
    """
    Ensure default heading styles exist in the document and match settings.

    Args:
        doc: The document to ensure styles for.
        settings: Style settings to use for formatting.
        level: Optional heading level (1-9) to ensure. When None, ensures levels 1-9.
        overwrite_existing: Whether to overwrite font settings on existing styles.
    """
    if level is None:
        levels: range | tuple[int, ...] = range(1, 10)
    elif 1 <= level <= 9:
        levels = (level,)
    else:
        return

    for heading_level in levels:
        style_name = f"Heading {heading_level}"
        try:
            if style_name in doc.styles:
                if not overwrite_existing:
                    continue
                style = doc.styles[style_name]
            else:
                style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)

            font = style.font
            font.name = settings.font_name
            font.bold = True
            font.size = settings.get_heading_size(heading_level)
        except (KeyError, ValueError) as exc:
            logger.warning("Failed to ensure %s style: %s", style_name, exc)


def ensure_table_style(doc: Document) -> None:
    """
    Ensure default table style exists in the document.

    Args:
        doc: The document to ensure the table style for.
    """
    style_name = "Table Grid"
    if style_name not in doc.styles:
        try:
            doc.styles.add_style(style_name, WD_STYLE_TYPE.TABLE)
        except (KeyError, ValueError) as exc:
            logger.warning("Failed to create %s style: %s", style_name, exc)


def create_style(
    doc: Document,
    style_name: str,
    style_type: WD_STYLE_TYPE = WD_STYLE_TYPE.PARAGRAPH,
    base_style: Optional[str] = None,
    font_props: Optional[Dict[str, Any]] = None,
    paragraph_props: Optional[Dict[str, Any]] = None,
    settings: StyleSettings = DEFAULT_SETTINGS,
) -> Any:
    """
    Create or update a style in the document.

    Args:
        doc: The document to add the style to.
        style_name: Name of the style to create or update.
        style_type: Type of style to create.
        base_style: Optional name of the base style to inherit from.
        font_props: Dictionary of font properties.
        paragraph_props: Dictionary of paragraph properties.
        settings: Style settings to use for defaults.

    Returns:
        The created or existing style.
    """
    if not isinstance(style_name, str) or not style_name.strip():
        raise ValidationError("style_name must be a non-empty string.")

    if style_name in doc.styles:
        existing_style = doc.styles[style_name]
        if existing_style.type != style_type:
            raise ValidationError(
                f"Style '{style_name}' already exists with type {existing_style.type.name}, "
                f"expected {style_type.name}."
            )

    if base_style is not None:
        if not isinstance(base_style, str) or base_style not in doc.styles:
            raise ValidationError(
                f"Base style '{base_style}' does not exist in the document. "
                "Specify an existing style name such as 'Normal'."
            )
        if doc.styles[base_style].type != style_type:
            raise ValidationError(
                f"Base style '{base_style}' has type {doc.styles[base_style].type.name}, "
                f"expected {style_type.name}."
            )

    # Validate font and paragraph properties before mutating doc.styles
    font_props_obj: Optional[FontProperties] = None
    if font_props:
        font_props_obj = FontProperties(**font_props, settings=settings)

    para_props: Optional[ParagraphProperties] = None
    if paragraph_props:
        para_props = ParagraphProperties(**paragraph_props)

    if style_name in doc.styles:
        style = doc.styles[style_name]
    else:
        style = doc.styles.add_style(style_name, style_type)

    if base_style is not None:
        style.base_style = doc.styles[base_style]

    if font_props and font_props_obj is not None:
        font = style.font
        if "name" in font_props and font_props_obj.name:
            font.name = font_props_obj.name
        if "size" in font_props and font_props_obj.size is not None:
            font.size = font_props_obj.size
        if "bold" in font_props and font_props_obj.bold is not None:
            font.bold = font_props_obj.bold
        if "italic" in font_props and font_props_obj.italic is not None:
            font.italic = font_props_obj.italic
        if "color" in font_props and font_props_obj.color is not None:
            font.color.rgb = font_props_obj.color

    if para_props is not None and hasattr(style, "paragraph_format"):
        para_format = style.paragraph_format
        if para_props.alignment is not None:
            para_format.alignment = para_props.alignment
        if para_props.spacing is not None:
            para_format.line_spacing = para_props.spacing
        if para_props.space_before is not None:
            para_format.space_before = para_props.space_before
        if para_props.space_after is not None:
            para_format.space_after = para_props.space_after

    return style
