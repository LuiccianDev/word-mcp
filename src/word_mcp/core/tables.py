"""
Table-related operations for Word Document Server.

This module provides functionality for working with tables in Word documents,
including formatting borders, applying styles, and copying tables between documents.
"""

import re
from typing import Any

from docx.document import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.table import Table, _Cell, _Row

from word_mcp.core.styles import copy_run_formatting
from word_mcp.exception import ValidationError


# Type aliases for better code readability
CellBorderStyle = dict[str, str | bool | int]
TableShading = list[list[str | None]]

VALID_BORDER_STYLES: dict[str, str] = {
    "none": "nil",
    "single": "single",
    "double": "double",
    "thick": "thick",
}
HEX_COLOR_RE = re.compile(r"\A[0-9A-Fa-f]{6}\Z")

MAX_TABLE_ROWS = 5_000
MAX_TABLE_COLS = 100
MAX_TABLE_CELLS = 50_000
MAX_TABLE_ROW_LIMIT = 100
MAX_TABLE_CELL_CHARS = 500
MAX_BULK_TABLE_ROWS_TOTAL = 200


def validate_table_dimensions(rows: int, cols: int) -> None:
    """Enforce positive and bounded table dimensions."""
    if rows <= 0 or cols <= 0:
        raise ValueError("Rows and columns must be positive integers")
    if rows > MAX_TABLE_ROWS or cols > MAX_TABLE_COLS or rows * cols > MAX_TABLE_CELLS:
        raise ValueError(
            f"Table dimensions ({rows}x{cols}) exceed limits "
            f"(max {MAX_TABLE_ROWS} rows, {MAX_TABLE_COLS} cols, {MAX_TABLE_CELLS} cells)."
        )


def set_cell_border(cell: _Cell, **kwargs: str | bool | int) -> None:
    """Set cell border properties with validation and type safety.

    Args:
        cell: The table cell to modify.
        **kwargs: Border properties including:
            - top/bottom/left/right: bool - Whether to apply the border
            - val: str - Border style (e.g., 'single', 'double', 'dashed')
            - sz: Union[str, int] - Border width in eighths of a point
            - space: Union[str, int] - Border spacing in points
            - color: str - Border color as hex RGB (e.g., 'FF0000' for red)

    Example:
        set_cell_border(
            cell,
            top=True,
            bottom=True,
            left=True,
            right=True,
            val='single',
            sz='4',
            space='0',
            color='000000'
        )
    """
    tc = cell._tc
    tc_properties = tc.get_or_add_tcPr()

    # Default border properties
    border_props = {
        "val": str(kwargs.get("val", "single")),
        "sz": str(kwargs.get("sz", "4")),
        "space": str(kwargs.get("space", "0")),
        "color": str(kwargs.get("color", "auto")),
    }

    # Get or create borders container
    tc_borders = _get_or_create_tc_borders(tc_properties)

    # Apply borders to specified sides
    for side in ["top", "bottom", "left", "right"]:
        if kwargs.get(side, False):
            border_tag = f"w:{side}"
            border_element = OxmlElement(border_tag)

            # Set border properties
            for attr, value in border_props.items():
                border_element.set(qn(f"w:{attr}"), value)

            # Add or update the border element
            existing_border = tc_borders.find(qn(border_tag))
            if existing_border is not None:
                tc_borders.remove(existing_border)
            tc_borders.append(border_element)


def validate_border_style(border_style: Any) -> str:
    """Validate and normalize a table border style name."""
    if not isinstance(border_style, str):
        allowed = ", ".join(sorted(VALID_BORDER_STYLES))
        raise ValidationError(
            f"Invalid border_style {border_style!r}. Allowed values: {allowed}."
        )
    normalized = border_style.strip().lower()
    if normalized not in VALID_BORDER_STYLES:
        allowed = ", ".join(sorted(VALID_BORDER_STYLES))
        raise ValidationError(
            f"Invalid border_style '{border_style}'. Allowed values: {allowed}."
        )
    return normalized


def validate_table_shading(shading: Any) -> None:
    """Validate that every non-empty shading cell is a 6-digit hex color."""
    if not isinstance(shading, list):
        raise ValidationError(
            "Invalid shading: expected a 2D list of 6-digit hex color strings."
        )
    for row_idx, row_colors in enumerate(shading):
        if not isinstance(row_colors, list):
            raise ValidationError(
                f"Invalid shading at row {row_idx}: expected a list of hex color strings."
            )
        for col_idx, color in enumerate(row_colors):
            if color is None or color == "":
                continue
            if not isinstance(color, str):
                raise ValidationError(
                    f"Invalid shading color {color!r} at row {row_idx}, col {col_idx}. "
                    "Expected a 6-digit hex color (e.g., '#FF0000' or 'FF0000')."
                )
            cleaned_color = color[1:] if color.startswith("#") else color
            if not HEX_COLOR_RE.match(cleaned_color):
                raise ValidationError(
                    f"Invalid shading color '{color}' at row {row_idx}, col {col_idx}. "
                    "Expected a 6-digit hex color (e.g., '#FF0000' or 'FF0000')."
                )


def apply_table_style(
    table: Table,
    has_header_row: bool = False,
    border_style: str | None = None,
    shading: TableShading | None = None,
) -> bool:
    """Apply consistent formatting to a table.

    Args:
        table: The table to format.
        has_header_row: If True, formats the first row as a header.
        border_style: Style for borders ('none', 'single', 'double', 'thick').
        shading: Optional 2D list of cell background colors (by row and column).

    Returns:
        bool: True if formatting was applied successfully, False otherwise.

    Raises:
        ValidationError: If border_style or any non-empty shading color is invalid.
    """
    normalized_border: str | None = None
    if border_style is not None:
        normalized_border = validate_border_style(border_style)
    if shading is not None:
        validate_table_shading(shading)

    try:
        # Format header row if requested
        if has_header_row and table.rows:
            _format_header_row(table.rows[0])

        # Apply borders if specified
        if normalized_border is not None:
            _apply_border_style(table, normalized_border)

        # Apply cell shading if specified
        if shading is not None:
            _apply_shading(table, shading)

        return True
    except ValidationError:
        raise
    except (OSError, ValueError, KeyError):
        return False


def copy_table(source_table: Table, target_doc: Document) -> Table:
    """Create a deep copy of a table in another document.

    Args:
        source_table: The table to copy.
        target_doc: The document to copy the table to.

    Returns:
        Table: The newly created table in the target document.

    Raises:
        ValueError: If the source table has no rows or columns.
    """
    if not source_table.rows or not source_table.columns:
        raise ValueError("Source table has no rows or columns")

    # Create a new table with matching dimensions
    new_table: Table = target_doc.add_table(
        rows=len(source_table.rows), cols=len(source_table.columns)
    )

    # Apply the same style if possible
    _apply_table_style(source_table, new_table)

    # Copy cell contents and formatting
    for i, row in enumerate(source_table.rows):
        for j, cell in enumerate(row.cells):
            if i < len(new_table.rows) and j < len(new_table.rows[i].cells):
                _copy_table_cell_contents(cell, new_table.cell(i, j))

    return new_table


def core_add_table(
    doc: Document, rows: int, cols: int, data: list[list[Any]] | None = None
) -> Table:
    """Add a table to a Word document.

    Args:
        doc: The Word document.
        rows: Number of rows in the table.
        cols: Number of columns in the table.
        data: Optional 2D array of data to fill the table.

    Returns:
        Table: The newly created table.
    """
    validate_table_dimensions(rows, cols)

    table: Table = doc.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"

    if data:
        for i, row_data in enumerate(data):
            if i >= rows:
                break
            for j, cell_value in enumerate(row_data):
                if j >= cols:
                    break
                table.cell(i, j).text = str(cell_value)

    return table


def _format_header_row(header_row: _Row) -> None:
    """Format a table header row by making all text bold.

    Args:
        header_row: The table row to format as a header.
    """
    for cell in header_row.cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True


def _apply_border_style(table: Table, border_style: str) -> None:
    """Apply consistent border style to all cells in a table.

    Args:
        table: The table to apply borders to.
        border_style: The style of border to apply.
    """
    normalized = validate_border_style(border_style)
    border_val = VALID_BORDER_STYLES[normalized]

    for row in table.rows:
        for cell in row.cells:
            set_cell_border(
                cell=cell,
                top=True,
                bottom=True,
                left=True,
                right=True,
                val=border_val,
                color="000000",
            )


def _apply_shading(table: Table, shading: TableShading) -> int:
    """Apply cell-by-cell shading to a table and return the count of shaded cells.

    Args:
        table: The table to apply shading to.
        shading: 2D list of color values (by row and column).
    """
    validate_table_shading(shading)
    shaded_count = 0

    for i, row_colors in enumerate(shading):
        if i >= len(table.rows):
            break

        for j, color in enumerate(row_colors):
            if j >= len(table.rows[i].cells) or not color:
                continue

            cleaned_color = color[1:] if color.startswith("#") else color
            cell = table.rows[i].cells[j]
            tc_pr = cell._tc.get_or_add_tcPr()
            existing_shd = tc_pr.find(qn("w:shd"))
            if existing_shd is not None:
                tc_pr.remove(existing_shd)
            shading_elm = parse_xml(
                f'<w:shd {nsdecls("w")} w:fill="{cleaned_color.upper()}"/>'
            )
            tc_pr.append(shading_elm)
            shaded_count += 1

    return shaded_count


def _apply_table_style(source_table: Table, target_table: Table) -> None:
    """Apply the style from source table to target table.

    Args:
        source_table: The source table with the desired style.
        target_table: The target table to apply the style to.
    """
    try:
        if source_table.style:
            target_table.style = source_table.style
    except (ValueError, KeyError):
        # Fall back to default grid style if source style is not available
        try:
            target_table.style = "Table Grid"
        except (ValueError, KeyError):
            # If Table Grid is not available, use default style
            pass


def _copy_table_cell_contents(source_cell: _Cell, target_cell: _Cell) -> None:
    """Copy text content from source cell to target cell.

    Args:
        source_cell: The cell to copy from.
        target_cell: The cell to copy to.
    """
    # Clear any existing content in the target cell
    target_cell.text = ""

    # Copy paragraph by paragraph to preserve formatting
    for source_paragraph in source_cell.paragraphs:
        if not source_paragraph.text.strip():
            continue

        # Create a new paragraph in the target cell
        target_paragraph = target_cell.add_paragraph()

        # Copy paragraph style and alignment
        target_paragraph.style = source_paragraph.style
        if source_paragraph.paragraph_format.alignment is not None:
            target_paragraph.paragraph_format.alignment = (
                source_paragraph.paragraph_format.alignment
            )
        # Copy text and formatting from each run
        for run in source_paragraph.runs:
            new_run = target_paragraph.add_run(run.text)
            copy_run_formatting(run, new_run)


def _get_or_create_tc_borders(tc_properties: Any) -> Any:
    """Get or create the tcBorders element in table cell properties.

    Args:
        tc_properties: The table cell properties element.

    Returns:
        The tcBorders element (existing or newly created).
    """
    borders = tc_properties.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_properties.append(borders)
    return borders


def _bound_cell_text(text: str) -> tuple[str, bool]:
    """Bound oversized cell text to protect LLM context windows."""
    if len(text) <= MAX_TABLE_CELL_CHARS:
        return text, False
    return text[:MAX_TABLE_CELL_CHARS] + "...", True


def _bound_row_cells(row: _Row) -> tuple[list[str], bool]:
    """Extract bounded cell texts for one table row and report whether any cell was clipped."""
    cells: list[str] = []
    truncated = False
    for cell in row.cells:
        bounded, was_clipped = _bound_cell_text(cell.text)
        truncated = truncated or was_clipped
        cells.append(bounded)
    return cells, truncated


def _summarize_table(
    idx: int,
    table: Table,
    *,
    include_rows: bool,
    offset: int,
    effective_limit: int,
) -> tuple[dict[str, Any], int]:
    """Build bounded summary (and optional row slice) for a single table."""
    row_count = len(table.rows)
    col_count = len(table.columns) if row_count > 0 else 0
    headers, cells_truncated = (
        _bound_row_cells(table.rows[0]) if row_count > 0 else ([], False)
    )
    entry: dict[str, Any] = {
        "table_index": idx,
        "row_count": row_count,
        "col_count": col_count,
        "headers": headers,
    }
    rows_returned = 0
    if include_rows:
        start_row = min(offset, row_count)
        end_row = min(row_count, start_row + effective_limit)
        rows: list[list[str]] = []
        for r in range(start_row, end_row):
            row_cells, row_clipped = _bound_row_cells(table.rows[r])
            cells_truncated = cells_truncated or row_clipped
            rows.append(row_cells)
        rows_returned = len(rows)
        entry["rows"] = rows
        entry["row_offset"] = offset
        entry["truncated"] = end_row < row_count
    if cells_truncated:
        entry["cells_truncated"] = True
    return entry, rows_returned


def core_get_tables(
    doc: Document,
    table_index: int | None = None,
    include_rows: bool = False,
    row_offset: int = 0,
    row_limit: int = 20,
) -> dict[str, Any]:
    """Inspect table metadata and optionally paginate table rows."""
    tables = doc.tables
    total_tables = len(tables)
    offset = max(0, int(row_offset))
    limit = min(max(1, int(row_limit)), MAX_TABLE_ROW_LIMIT)

    if table_index is not None:
        if table_index < 0 or table_index >= total_tables:
            raise IndexError(
                f"Table index {table_index} is out of range (0-{total_tables - 1})"
                if total_tables > 0
                else "Document contains no tables"
            )
        targets = [(table_index, tables[table_index])]
    else:
        targets = list(enumerate(tables))

    summaries: list[dict[str, Any]] = []
    remaining_bulk_rows = MAX_BULK_TABLE_ROWS_TOTAL
    for idx, table in targets:
        effective_limit = (
            limit if table_index is not None else min(limit, remaining_bulk_rows)
        )
        entry, rows_returned = _summarize_table(
            idx,
            table,
            include_rows=include_rows,
            offset=offset,
            effective_limit=effective_limit,
        )
        if include_rows and table_index is None:
            remaining_bulk_rows = max(0, remaining_bulk_rows - rows_returned)
        summaries.append(entry)

    return {"total_tables": total_tables, "tables": summaries}
