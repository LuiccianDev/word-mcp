"""Unit tests for linear table traversal, OxmlElement shading, and merged-cell parity."""

from __future__ import annotations

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table

from word_mcp.core.batch import render_element
from word_mcp.core.tables import (
    apply_table_style,
    copy_table,
    core_add_table,
    core_get_tables,
)
from word_mcp.utils.document_utils import core_get_document_structure


def _forbid_table_cell(monkeypatch: pytest.MonkeyPatch) -> None:
    def _fail(*_args: object, **_kwargs: object) -> None:
        raise AssertionError("Table.cell() must not be called during linear traversal")

    monkeypatch.setattr(Table, "cell", _fail)


def test_core_add_table_handles_short_and_oversized_rows_without_table_cell(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _forbid_table_cell(monkeypatch)
    doc = Document()
    data = [
        ["H1", "H2", "H3", "EXTRA_COL"],
        ["only_one"],
        ["R2C0", "R2C1", "R2C2"],
        ["EXTRA_ROW_0", "EXTRA_ROW_1", "EXTRA_ROW_2"],
    ]

    table = core_add_table(doc, rows=3, cols=3, data=data)

    extracted = [[cell.text for cell in row.cells] for row in table.rows]
    assert extracted == [
        ["H1", "H2", "H3"],
        ["only_one", "", ""],
        ["R2C0", "R2C1", "R2C2"],
    ]


def test_copy_table_preserves_formatting_and_merged_cells_without_table_cell(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    src_doc = Document()
    src_table = src_doc.add_table(rows=3, cols=3)
    src_table.style = "Table Grid"

    # Populate and format cells before forbidding Table.cell for the copy operation
    p0 = src_table.rows[0].cells[0].paragraphs[0]
    run = p0.add_run("Merged Header")
    run.bold = True
    src_table.rows[0].cells[0].merge(src_table.rows[0].cells[1])  # gridSpan
    src_table.rows[0].cells[2].text = "Right"

    src_table.rows[1].cells[0].text = "Vertical"
    src_table.rows[1].cells[0].merge(src_table.rows[2].cells[0])  # vMerge
    src_table.rows[1].cells[1].text = "B1"
    src_table.rows[1].cells[2].text = "C1"
    src_table.rows[2].cells[1].text = "B2"
    src_table.rows[2].cells[2].text = "C2"

    _forbid_table_cell(monkeypatch)
    dst_doc = Document()
    copied = copy_table(src_table, dst_doc)

    assert len(copied.rows) == 3
    assert len(copied.columns) == 3
    assert copied.rows[0].cells[0].text.strip() == "Merged Header"
    assert copied.rows[0].cells[1].text.strip() == "Merged Header"
    assert copied.rows[0].cells[2].text.strip() == "Right"
    assert copied.rows[1].cells[0].text.strip() == "Vertical"
    assert copied.rows[2].cells[0].text.strip() == "Vertical"
    assert copied.rows[2].cells[2].text.strip() == "C2"

    bold_runs = [
        r.bold
        for p in copied.rows[0].cells[0].paragraphs
        for r in p.runs
        if r.text == "Merged Header"
    ]
    assert bold_runs == [True]


def test_apply_table_style_shading_uses_oxml_element_and_replaces_existing(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    doc = Document()
    table = doc.add_table(rows=2, cols=3)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = f"R{r_idx}C{c_idx}"

    # Horizontally merge first two cells in row 1 to verify merged-cell compatibility
    table.rows[1].cells[0].merge(table.rows[1].cells[1])

    _forbid_table_cell(monkeypatch)

    from word_mcp.exception import ValidationError

    with pytest.raises(ValidationError, match="INVALID"):
        apply_table_style(
            table,
            has_header_row=True,
            border_style="single",
            shading=[
                ["#112233", "AABBCC", None],
                ["INVALID", "#445566", "778899"],
            ],
        )

    ok_first = apply_table_style(
        table,
        has_header_row=True,
        border_style="single",
        shading=[
            ["#112233", "AABBCC", None],
            [None, "#445566", "778899"],
        ],
    )
    assert ok_first is True

    # Header row runs must be bold
    for cell in table.rows[0].cells:
        assert all(run.bold for p in cell.paragraphs for run in p.runs)

    # Verify exact <w:shd w:fill="..."> XML on shaded cells
    shd_0_0 = table.rows[0].cells[0]._tc.get_or_add_tcPr().findall(qn("w:shd"))
    assert len(shd_0_0) == 1
    assert shd_0_0[0].get(qn("w:fill")) == "112233"

    shd_0_1 = table.rows[0].cells[1]._tc.get_or_add_tcPr().findall(qn("w:shd"))
    assert len(shd_0_1) == 1
    assert shd_0_1[0].get(qn("w:fill")) == "AABBCC"

    shd_0_2 = table.rows[0].cells[2]._tc.get_or_add_tcPr().findall(qn("w:shd"))
    assert shd_0_2 == []

    # Merged cell (row 1, cols 0..1) gets the valid second color without duplicate <w:shd>
    shd_1_0 = table.rows[1].cells[0]._tc.get_or_add_tcPr().findall(qn("w:shd"))
    assert len(shd_1_0) == 1
    assert shd_1_0[0].get(qn("w:fill")) == "445566"

    shd_1_2 = table.rows[1].cells[2]._tc.get_or_add_tcPr().findall(qn("w:shd"))
    assert len(shd_1_2) == 1
    assert shd_1_2[0].get(qn("w:fill")) == "778899"

    # Re-applying shading must replace existing <w:shd> rather than duplicating it
    ok_second = apply_table_style(
        table,
        shading=[["#FF00AA"]],
    )
    assert ok_second is True
    shd_0_0_after = table.rows[0].cells[0]._tc.get_or_add_tcPr().findall(qn("w:shd"))
    assert len(shd_0_0_after) == 1
    assert shd_0_0_after[0].get(qn("w:fill")) == "FF00AA"


def test_render_element_table_with_and_without_headers_and_short_rows(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _forbid_table_cell(monkeypatch)
    doc = Document()

    render_element(
        doc,
        {
            "type": "table",
            "headers": ["Col A", "Col B", "Col C"],
            "rows": [
                ["a1", "b1"],
                ["a2", "b2", "c2", "ignored"],
            ],
        },
    )
    render_element(
        doc,
        {
            "type": "table",
            "rows": [
                ["x1", "y1"],
                ["x2"],
            ],
        },
    )

    t1, t2 = doc.tables
    assert [[c.text for c in r.cells] for r in t1.rows] == [
        ["Col A", "Col B", "Col C"],
        ["a1", "b1", ""],
        ["a2", "b2", "c2"],
    ]
    for cell in t1.rows[0].cells:
        assert all(run.bold for run in cell.paragraphs[0].runs)

    assert [[c.text for c in r.cells] for r in t2.rows] == [
        ["x1", "y1"],
        ["x2", ""],
    ]


def test_core_get_tables_pagination_and_merged_cells_without_table_cell(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    doc = Document()
    table = doc.add_table(rows=5, cols=3)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = f"R{r_idx}C{c_idx}"
    table.rows[2].cells[0].merge(table.rows[2].cells[1])

    _forbid_table_cell(monkeypatch)
    result = core_get_tables(
        doc, table_index=0, include_rows=True, row_offset=1, row_limit=2
    )

    assert result["total_tables"] == 1
    entry = result["tables"][0]
    assert entry["row_count"] == 5
    assert entry["col_count"] == 3
    assert entry["headers"] == ["R0C0", "R0C1", "R0C2"]
    assert entry["row_offset"] == 1
    assert entry["truncated"] is True
    assert len(entry["rows"]) == 2
    assert entry["rows"][0] == ["R1C0", "R1C1", "R1C2"]
    assert entry["rows"][1][0] == entry["rows"][1][1]
    assert entry["rows"][1][2] == "R2C2"


def test_core_get_document_structure_preview_irregular_and_merged_rows(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    doc = Document()
    table = doc.add_table(rows=4, cols=4)
    table.rows[0].cells[0].text = "A" * 25
    table.rows[0].cells[1].text = "Short"
    table.rows[0].cells[2].text = "Third"

    # Merge horizontally in row 1
    table.rows[1].cells[0].text = "Span"
    table.rows[1].cells[0].merge(table.rows[1].cells[1])
    table.rows[1].cells[2].text = "R1C2"

    # Make row 2 irregular (only 1 <w:tc> element) to test "N/A" fallback
    row2_tr = table.rows[2]._tr
    for tc in list(row2_tr.tc_lst)[1:]:
        row2_tr.remove(tc)
    table.rows[2].cells[0].text = "OnlyCol0"

    _forbid_table_cell(monkeypatch)
    structure = core_get_document_structure(doc)

    assert len(structure["tables"]) == 1
    table_info = structure["tables"][0]
    assert table_info["rows"] == 4
    assert table_info["columns"] == 4
    assert table_info["preview"] == [
        ["A" * 20 + "...", "Short", "Third"],
        ["Span", "Span", "R1C2"],
        ["OnlyCol0", "N/A", "N/A"],
    ]
