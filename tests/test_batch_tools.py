"""Tests for batch and composite document building tools."""

import base64
import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn

from word_mcp.core.batch import (
    MAX_BATCH_ELEMENTS,
    MAX_LIST_DEPTH,
    _append_inline_hyperlink,
    _render_list_items,
    add_inline_formatted_text,
    apply_document_settings,
    parse_markdown_to_elements,
    render_element,
    render_elements_batch,
    validate_batch_elements,
)
from word_mcp.tools import batch_tools, content_tools, format_tools


class TestBatchTools(unittest.IsolatedAsyncioTestCase):
    """Test suite for high-efficiency batch tools."""

    def setUp(self) -> None:
        self.temp_dir = TemporaryDirectory()
        self.doc_path = str(Path(self.temp_dir.name) / "test_doc.docx")
        os.environ["WORD_MCP_DIRS"] = self.temp_dir.name

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    async def test_build_document_complete(self) -> None:
        """Test building a complete document with typography, margins, header, footer, and elements in 1 pass."""
        elements = [
            {
                "type": "heading",
                "text": "1. Resumen Ejecutivo",
                "level": 1,
                "alignment": "center",
            },
            {
                "type": "paragraph",
                "text": "Este es el primer párrafo con texto en **negrita** y *cursiva*.",
                "alignment": "justify",
                "space_after": 8,
            },
            {
                "type": "table",
                "headers": ["Categoría", "Q1", "Q2"],
                "rows": [
                    ["Ingresos", "$100k", "$120k"],
                    ["Gastos", "$60k", "$70k"],
                ],
                "style": "Table Grid",
            },
            {"type": "page_break"},
            {"type": "heading", "text": "2. Plan de Acción", "level": 2},
            {"type": "bullet_list", "items": ["Acción 1", "Acción 2"]},
            {"type": "numbered_list", "items": ["Paso A", "Paso B"]},
            {"type": "callout", "text": "Nota importante de advertencia."},
        ]

        result = await batch_tools.build_document(
            filename=self.doc_path,
            title="Informe de Prueba",
            author="Tester",
            preset="formal",
            font_name="Times New Roman",
            font_size=12.0,
            line_spacing=1.5,
            space_after=6.0,
            margins={"top": 2.5, "bottom": 2.5, "left": 3.0, "right": 2.5},
            header_text="Header de Prueba",
            footer_text="Footer Confidencial",
            page_numbers=True,
            elements=elements,
        )

        self.assertEqual(result["status"], "success")
        self.assertTrue(os.path.exists(self.doc_path))
        self.assertGreater(result["total_elements"], 5)
        self.assertIn("headings", result["summary"])

        # Inspect resulting DOCX
        doc = Document(self.doc_path)
        self.assertEqual(doc.core_properties.title, "Informe de Prueba")
        self.assertEqual(doc.core_properties.author, "Tester")

        # Verify sections, margins, and header
        section = doc.sections[0]
        self.assertIn("Header de Prueba", section.header.paragraphs[0].text)
        self.assertIn("Footer Confidencial", section.footer.paragraphs[0].text)

        # Verify tables and paragraphs
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(len(doc.tables[0].rows), 3)  # header + 2 data rows
        self.assertEqual(doc.tables[0].rows[0].cells[0].text, "Categoría")

    async def test_create_from_markdown(self) -> None:
        """Test generating a styled document directly from Markdown text."""
        md_text = """# Título Principal
Este es un párrafo de introducción con **texto destacado**.

## Subsección 1
- Primer elemento de lista
- Segundo elemento de lista

| Producto | Cantidad | Precio |
|---|---|---|
| Widget A | 10 | $5.00 |
| Widget B | 25 | $12.50 |

> Nota destacada en bloque.

---
# Segunda Página
Texto después del salto de página.
"""
        result = await batch_tools.create_from_markdown(
            filename=self.doc_path,
            markdown_content=md_text,
            title="Documento Markdown",
            header_text="Doc Markdown",
            page_numbers=True,
            preset="modern",
        )

        self.assertEqual(result["status"], "success")
        self.assertTrue(os.path.exists(self.doc_path))

        doc = Document(self.doc_path)
        self.assertGreaterEqual(len(doc.paragraphs), 4)
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(doc.tables[0].rows[0].cells[0].text, "Producto")
        self.assertEqual(doc.tables[0].rows[1].cells[1].text, "10")

    async def test_batch_add_content(self) -> None:
        """Test appending content elements to an existing document."""
        # Create base doc
        doc = Document()
        doc.add_paragraph("Texto inicial.")
        doc.save(self.doc_path)

        elements = [
            {"type": "heading", "text": "Sección Anexa", "level": 2},
            {"type": "paragraph", "text": "Texto anexo en lote."},
        ]

        result = await batch_tools.batch_add_content(
            filename=self.doc_path,
            elements=elements,
        )

        self.assertEqual(result["status"], "success")
        self.assertEqual(result["total_elements"], 2)

        doc = Document(self.doc_path)
        texts = [p.text for p in doc.paragraphs]
        self.assertIn("Sección Anexa", texts)
        self.assertIn("Texto anexo en lote.", texts)

    async def test_parameter_alias_tolerance(self) -> None:
        """Test that tools accept 'filename' or 'file_path' transparently without errors."""
        doc = Document()
        doc.add_paragraph("Párrafo de prueba para bookmark.")
        doc.save(self.doc_path)

        # Call add_header using filename instead of file_path
        res_header = await format_tools.add_header(
            filename=self.doc_path,
            text="Header con alias filename",
        )
        self.assertEqual(res_header["status"], "success")

        # Call add_footer using filename instead of file_path
        res_footer = await format_tools.add_footer(
            filename=self.doc_path,
            text="Footer con alias filename",
        )
        self.assertEqual(res_footer["status"], "success")

        # Call add_bookmark using filename instead of file_path
        res_bm = await content_tools.add_bookmark(
            filename=self.doc_path,
            paragraph_index=0,
            name="bm_test",
        )
        self.assertEqual(res_bm["status"], "success")

    async def test_build_document_image_and_callout_title(self) -> None:
        """Test image element with caption and callout title rendering."""
        import base64

        png_bytes = base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
        )
        img_path = os.path.join(self.temp_dir.name, "pixel.png")
        with open(img_path, "wb") as fh:
            fh.write(png_bytes)

        result = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[
                {"type": "callout", "title": "NOTE", "text": "Important detail"},
                {
                    "type": "image",
                    "path": img_path,
                    "width": 1.5,
                    "caption": "Figure 1",
                    "alignment": "center",
                },
            ],
        )
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["element_counts"]["callout"], 1)
        self.assertEqual(result["element_counts"]["image"], 1)

        doc = Document(self.doc_path)
        texts = [p.text for p in doc.paragraphs]
        self.assertIn("NOTE: Important detail", texts)
        self.assertIn("Figure 1", texts)
        self.assertEqual(len(doc.inline_shapes), 1)

        bad = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "image", "path": img_path, "width": -1}],
        )
        self.assertEqual(bad["status"], "error")

    def test_add_inline_formatted_text_hyperlinks(self) -> None:
        """Test inline markdown [label](url) and [label](#bookmark) hyperlinks."""
        from docx.oxml.ns import qn

        from word_mcp.core.batch import add_inline_formatted_text

        doc = Document()
        p = doc.add_paragraph()
        add_inline_formatted_text(
            p,
            "Visit [Word MCP](https://example.com) or [Top](#top_bm) and [Bad]() **bold**.",
        )
        hyperlinks = p._p.findall(qn("w:hyperlink"))
        self.assertEqual(len(hyperlinks), 2)
        self.assertIn("Visit ", p.text)
        self.assertIn("[Bad]()", p.text)

    async def test_styled_callout_box_variants(self) -> None:
        """Test styled callout boxes in build_document and invalid variant rejection."""
        from docx.oxml.ns import qn

        result = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[
                {
                    "type": "callout",
                    "variant": "warning",
                    "text": "Verify **load limits** before deployment.",
                },
                {
                    "type": "callout",
                    "variant": "tip",
                    "title": "Pro Tip",
                    "text": "Use compact mode.",
                },
            ],
        )
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["element_counts"]["callout"], 2)

        doc = Document(self.doc_path)
        self.assertEqual(len(doc.tables), 2)

        warn_cell = doc.tables[0].cell(0, 0)
        self.assertIn("WARNING", warn_cell.text)
        self.assertIn("Verify load limits before deployment.", warn_cell.text)
        tc_pr = warn_cell._tc.tcPr
        shd = tc_pr.find(qn("w:shd"))
        self.assertIsNotNone(shd)
        self.assertEqual(shd.get(qn("w:fill")), "FFF8C5")
        left_border = tc_pr.find(qn("w:tcBorders")).find(qn("w:left"))
        self.assertEqual(left_border.get(qn("w:color")), "9A6700")

        tip_cell = doc.tables[1].cell(0, 0)
        self.assertIn("Pro Tip", tip_cell.text)
        self.assertIn("Use compact mode.", tip_cell.text)

        bad = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "callout", "variant": "unknown", "text": "Nope"}],
        )
        self.assertEqual(bad["status"], "error")

    async def test_create_from_markdown_github_alerts(self) -> None:
        """Test GitHub-style alerts render as callout boxes while plain quotes stay paragraphs."""
        md = (
            "# Report\n\n"
            "> [!NOTE]\n"
            "> First line of note.\n"
            "> Second line with **bold**.\n\n"
            "> [!CAUTION]\n"
            "> Do not skip validation.\n\n"
            "> Plain quote stays a paragraph.\n"
        )
        result = await batch_tools.create_from_markdown(
            filename=self.doc_path,
            markdown_content=md,
        )
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["element_counts"]["callout"], 3)

        doc = Document(self.doc_path)
        self.assertEqual(len(doc.tables), 2)
        self.assertIn("NOTE", doc.tables[0].cell(0, 0).text)
        self.assertIn(
            "First line of note. Second line with bold.", doc.tables[0].cell(0, 0).text
        )
        self.assertIn("CAUTION", doc.tables[1].cell(0, 0).text)
        self.assertIn("Do not skip validation.", doc.tables[1].cell(0, 0).text)

        para_texts = [p.text for p in doc.paragraphs]
        self.assertIn("Plain quote stays a paragraph.", para_texts)

    async def test_missing_filename_guards(self) -> None:
        """Test missing filename returns validation OperationError and unwrapped calls raise ValidationError."""
        from word_mcp.exception import ValidationError

        build_res = await batch_tools.build_document(elements=[])
        self.assertEqual(build_res["status"], "error")
        self.assertEqual(build_res["error_type"], "validation")

        md_res = await batch_tools.create_from_markdown(markdown_content="# Title")
        self.assertEqual(md_res["status"], "error")
        self.assertEqual(md_res["error_type"], "validation")

        append_res = await batch_tools.batch_add_content(elements=[])
        self.assertEqual(append_res["status"], "error")
        self.assertEqual(append_res["error_type"], "validation")

        with self.assertRaises(ValidationError):
            batch_tools.build_document.__wrapped__(filename=None)

        with self.assertRaises(ValidationError):
            batch_tools.create_from_markdown.__wrapped__(
                markdown_content="# Title", filename=None
            )

        with self.assertRaises(ValidationError):
            batch_tools.batch_add_content.__wrapped__(elements=[], filename=None)

    def test_render_elements_batch_invalid_table_style_fails_fast(
        self,
    ) -> None:
        """Test unknown or mismatched table styles fail fast with ValidationError."""
        from word_mcp.core.batch import render_elements_batch
        from word_mcp.exception import ValidationError

        doc = Document()
        elements = [
            {
                "type": "table",
                "headers": ["Col A", "Col B"],
                "rows": [["1", "2"]],
                "style": "NonExistentTableStyle",
            },
        ]

        with self.assertRaises(ValidationError) as ctx:
            render_elements_batch(doc, elements)
        self.assertIn("NonExistentTableStyle", str(ctx.exception))
        self.assertEqual(len(doc.tables), 0)

        with self.assertRaises(ValidationError) as ctx_type:
            render_elements_batch(
                doc,
                [
                    {
                        "type": "table",
                        "headers": ["Col C", "Col D"],
                        "rows": [["3", "4"]],
                        "style": "Normal",
                    }
                ],
            )
        self.assertIn("Normal", str(ctx_type.exception))
        self.assertEqual(len(doc.tables), 0)

    async def test_nested_list_level_zero_enforces_call_depth_limit(self) -> None:
        """Nested dicts resetting level=0 must hit call-depth limit instead of RecursionError."""
        from word_mcp.core.batch import MAX_LIST_DEPTH

        # Build a chain deeper than MAX_LIST_DEPTH where every node resets level=0
        node: dict[str, object] = {"text": "leaf", "level": 0}
        for i in range(MAX_LIST_DEPTH + 2):
            node = {"text": f"node-{i}", "level": 0, "children": [node]}

        bad = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "bullet_list", "items": [node]}],
        )
        self.assertEqual(bad["status"], "error")
        self.assertEqual(bad["error_type"], "validation")
        self.assertIn("nesting depth", bad["message"].lower())

        # Valid nesting within MAX_LIST_DEPTH still succeeds with indentation
        valid_node: dict[str, object] = {
            "text": "parent",
            "level": 0,
            "children": [{"text": "child", "level": 2}],
        }
        ok = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "bullet_list", "items": [valid_node]}],
        )
        self.assertEqual(ok["status"], "success")
        doc = Document(self.doc_path)
        self.assertEqual([p.text for p in doc.paragraphs], ["parent", "child"])

    async def test_aggregate_batch_budgets_enforced(self) -> None:
        """Aggregate limits cap nested items + references, total table cells, and image bytes."""
        import base64
        from unittest.mock import patch

        # 1. Aggregate rendered items across nested lists and references
        with patch("word_mcp.core.batch.MAX_BATCH_ITEMS", 5):
            over_items = await batch_tools.build_document(
                filename=self.doc_path,
                elements=[
                    {
                        "type": "bullet_list",
                        "items": [
                            {"text": "a", "children": ["b", "c"]},
                        ],
                    },
                    {
                        "type": "references",
                        "items": ["Ref 1", "Ref 2", "Ref 3"],
                    },
                ],
            )
            self.assertEqual(over_items["status"], "error")
            self.assertEqual(over_items["error_type"], "validation")
            self.assertIn("items", over_items["message"].lower())

        # 2. Aggregate table cells across multiple tables
        with patch("word_mcp.core.batch.MAX_BATCH_TABLE_CELLS", 10):
            over_cells = await batch_tools.build_document(
                filename=self.doc_path,
                elements=[
                    {
                        "type": "table",
                        "headers": ["A", "B"],
                        "rows": [["1", "2"], ["3", "4"]],  # 3x2 = 6 cells
                    },
                    {
                        "type": "table",
                        "headers": ["C", "D"],
                        "rows": [["5", "6"], ["7", "8"]],  # +6 = 12 > 10
                    },
                ],
            )
            self.assertEqual(over_cells["status"], "error")
            self.assertEqual(over_cells["error_type"], "validation")
            self.assertIn("table cells", over_cells["message"].lower())

        # 3. Aggregate embedded image bytes
        png_bytes = base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
        )
        img_path = os.path.join(self.temp_dir.name, "budget_pixel.png")
        with open(img_path, "wb") as fh:
            fh.write(png_bytes)

        with patch("word_mcp.core.batch.MAX_BATCH_IMAGE_BYTES", len(png_bytes)):
            over_imgs = await batch_tools.build_document(
                filename=self.doc_path,
                elements=[
                    {"type": "image", "path": img_path},
                    {"type": "image", "path": img_path},
                ],
            )
            self.assertEqual(over_imgs["status"], "error")
            self.assertEqual(over_imgs["error_type"], "validation")
            self.assertIn("image bytes", over_imgs["message"].lower())

    async def test_malformed_batch_elements_report_index_type_and_field(self) -> None:
        """Test malformed batch elements return validation errors with index, type, and field."""
        # Non-dict element at index 1
        non_dict = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "paragraph", "text": "ok"}, "not-a-dict"],  # type: ignore[list-item]
        )
        self.assertEqual(non_dict["status"], "error")
        self.assertEqual(non_dict["error_type"], "validation")
        self.assertFalse(non_dict["recoverable"])
        self.assertIn("index 1", non_dict["message"])

        # Non-string element type
        bad_type = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": 123, "text": "hello"}],
        )
        self.assertEqual(bad_type["status"], "error")
        self.assertEqual(bad_type["error_type"], "validation")
        self.assertFalse(bad_type["recoverable"])
        self.assertIn("index 0", bad_type["message"])
        self.assertIn("type", bad_type["message"])

        # Non-string paragraph text (previously raised raw TypeError from re.split)
        bad_text = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[
                {"type": "heading", "text": "Intro", "level": 1},
                {"type": "paragraph", "text": 42},
            ],
        )
        self.assertEqual(bad_text["status"], "error")
        self.assertEqual(bad_text["error_type"], "validation")
        self.assertFalse(bad_text["recoverable"])
        self.assertIn("index 1", bad_text["message"])
        self.assertIn("paragraph", bad_text["message"])
        self.assertIn("text", bad_text["message"])

        # Invalid heading level and non-list bullet items
        bad_level = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "heading", "text": "Title", "level": "not-an-int"}],
        )
        self.assertEqual(bad_level["status"], "error")
        self.assertEqual(bad_level["error_type"], "validation")
        self.assertIn("level", bad_level["message"])

        bad_items = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "bullet_list", "items": 99}],
        )
        self.assertEqual(bad_items["status"], "error")
        self.assertEqual(bad_items["error_type"], "validation")
        self.assertIn("items", bad_items["message"])


    async def test_build_document_overwrites_existing_document(self) -> None:
        """build_document must replace an existing .docx rather than appending to it."""
        existing = Document()
        for i in range(5):
            existing.add_paragraph(f"Legacy paragraph {i}")
        existing.save(self.doc_path)

        result = await batch_tools.build_document(
            filename=self.doc_path,
            elements=[{"type": "paragraph", "text": "Fresh replacement paragraph"}],
        )
        self.assertEqual(result["status"], "success")

        reloaded = Document(self.doc_path)
        self.assertEqual(
            [p.text for p in reloaded.paragraphs],
            ["Fresh replacement paragraph"],
        )

    async def test_create_from_markdown_overwrites_existing_document(self) -> None:
        """create_from_markdown must replace an existing .docx rather than appending."""
        existing = Document()
        existing.add_paragraph("Old content line 1")
        existing.add_paragraph("Old content line 2")
        existing.save(self.doc_path)

        result = await batch_tools.create_from_markdown(
            filename=self.doc_path,
            markdown_content="# Fresh Heading\n\nFresh body paragraph.",
        )
        self.assertEqual(result["status"], "success")

        reloaded = Document(self.doc_path)
        texts = [p.text for p in reloaded.paragraphs]
        self.assertNotIn("Old content line 1", texts)
        self.assertNotIn("Old content line 2", texts)
        self.assertIn("Fresh Heading", texts)
        self.assertIn("Fresh body paragraph.", texts)

    def test_document_context_create_mode_preserves_existing_on_error(self) -> None:
        """A failure during mode='create' must leave the existing file intact with no temp leftovers."""
        from word_mcp.core.document_context import document_context

        existing = Document()
        existing.add_paragraph("Original preserved content")
        existing.save(self.doc_path)

        with self.assertRaisesRegex(RuntimeError, "mid-build failure"):
            with document_context(self.doc_path, mode="create") as doc:
                doc.add_paragraph("Partial new content")
                raise RuntimeError("mid-build failure")

        reloaded = Document(self.doc_path)
        self.assertEqual(
            [p.text for p in reloaded.paragraphs], ["Original preserved content"]
        )
        leftovers = [p.name for p in Path(self.temp_dir.name).iterdir()]
        self.assertEqual(leftovers, ["test_doc.docx"])


    def test_core_batch_edit_combined_operations_index_consistency(self) -> None:
        """Test that core_batch_edit keeps live paragraph indices consistent across mixed ops."""
        from word_mcp.core.content import core_batch_edit

        doc = Document()
        doc.add_paragraph("Alpha token")
        doc.add_paragraph("Beta token")
        doc.add_paragraph("Gamma")

        result = core_batch_edit(
            doc,
            [
                {"op": "replace_text", "old_text": "token", "new_text": "updated"},
                {
                    "op": "insert_after_paragraph",
                    "paragraph_index": 0,
                    "text": "Inserted after 0",
                    "style": "Heading 2",
                },
                {
                    "op": "replace_paragraph",
                    "paragraph_index": 1,
                    "text": "Edited inserted paragraph",
                },
                {"op": "delete_paragraph", "paragraph_index": 2},
                {
                    "op": "insert_after_paragraph",
                    "paragraph_index": 2,
                    "text": "Tail paragraph",
                },
            ],
        )

        self.assertEqual(result["applied_count"], 5)
        self.assertEqual(result["operations"][0]["replacements"], 2)
        self.assertEqual(
            [p.text for p in doc.paragraphs],
            [
                "Alpha updated",
                "Edited inserted paragraph",
                "Gamma",
                "Tail paragraph",
            ],
        )
        self.assertEqual(doc.paragraphs[1].style.name, "Heading 2")

        with self.assertRaises(IndexError):
            core_batch_edit(doc, [{"op": "delete_paragraph", "paragraph_index": 99}])

    def test_parse_markdown_numbered_lists_and_malformed_headings(self) -> None:
        """Test flat/nested numbered lists and '#' lines without space in Markdown."""
        md = (
            "#hashtag-not-a-heading\n"
            "####### Seven hashes also paragraph\n"
            "1. First item\n"
            "  1. Nested level one\n"
            "    2. Nested level two\n"
            "2. Second top item\n"
        )
        elements = parse_markdown_to_elements(md)

        self.assertEqual(
            elements[0], {"type": "paragraph", "text": "#hashtag-not-a-heading"}
        )
        self.assertEqual(
            elements[1],
            {"type": "paragraph", "text": "####### Seven hashes also paragraph"},
        )
        self.assertEqual(elements[2]["type"], "numbered_list")
        self.assertEqual(
            elements[2]["items"],
            [
                "First item",
                {"text": "Nested level one", "level": 1},
                {"text": "Nested level two", "level": 2},
                "Second top item",
            ],
        )

    def test_apply_document_settings_page_size_orientation_and_partial_margins(
        self,
    ) -> None:
        """Test page_size, landscape orientation, invalid orientation, and partial margins."""
        doc = Document()
        config = apply_document_settings(
            doc,
            page_size="a4",
            orientation="landscape",
            margins={"top": 2.0, "right": 1.5},
            footer_text="Confidential Footer",
            page_numbers=False,
        )
        self.assertEqual(config["page_size"], "a4")
        section = doc.sections[0]
        self.assertEqual(section.orientation, WD_ORIENT.LANDSCAPE)
        self.assertGreater(section.page_width, section.page_height)
        self.assertAlmostEqual(section.top_margin.cm, 2.0, places=1)
        self.assertAlmostEqual(section.right_margin.cm, 1.5, places=1)
        self.assertEqual(section.footer.paragraphs[0].text, "Confidential Footer")

        # Empty margins dict exercises all skipped margin branches
        doc_partial = Document()
        apply_document_settings(doc_partial, margins={})
        self.assertEqual(doc_partial.sections[0].orientation, WD_ORIENT.PORTRAIT)

        # Invalid orientation must raise ValueError
        with self.assertRaises(ValueError):
            apply_document_settings(Document(), orientation="diagonal")

    def test_render_list_items_nesting_types_and_depth_limits(self) -> None:
        """Test _render_list_items with strings, nested dicts, nested lists, and depth bounds."""
        doc = Document()
        _render_list_items(doc, "Single string item", "List Bullet")
        self.assertEqual(len(doc.paragraphs), 1)
        self.assertEqual(doc.paragraphs[0].text, "Single string item")

        doc_nested = Document()
        _render_list_items(
            doc_nested,
            [
                {
                    "text": "Parent item",
                    "level": 0,
                    "children": [
                        {"text": "Child dict item", "level": 1},
                        ["Nested list string item"],
                    ],
                },
                {"text": "Leaf dict without children", "level": 2},
            ],
            "List Number",
        )
        texts = [p.text for p in doc_nested.paragraphs]
        self.assertEqual(
            texts,
            [
                "Parent item",
                "Child dict item",
                "Nested list string item",
                "Leaf dict without children",
            ],
        )
        self.assertAlmostEqual(
            doc_nested.paragraphs[1].paragraph_format.left_indent.cm, 0.63, places=2
        )
        self.assertAlmostEqual(
            doc_nested.paragraphs[2].paragraph_format.left_indent.cm, 1.26, places=2
        )
        self.assertAlmostEqual(
            doc_nested.paragraphs[3].paragraph_format.left_indent.cm, 1.26, places=2
        )

        # Depth limit exceeded via _depth
        with self.assertRaises(ValueError):
            _render_list_items(
                Document(), ["Too deep"], "List Bullet", _depth=MAX_LIST_DEPTH + 1
            )

        # Negative or excessive explicit item level
        with self.assertRaises(ValueError):
            _render_list_items(
                Document(), [{"text": "Neg", "level": -1}], "List Bullet"
            )
        with self.assertRaises(ValueError):
            _render_list_items(
                Document(),
                [{"text": "Over", "level": MAX_LIST_DEPTH + 1}],
                "List Bullet",
            )

    def test_render_element_paragraph_formatting_and_headerless_table(self) -> None:
        """Test paragraph line_spacing/bold/italic and table without headers or invalid style."""
        doc = Document()
        elem_type = render_element(
            doc,
            {
                "type": "paragraph",
                "text": "Formatted paragraph",
                "line_spacing": 1.25,
                "bold": True,
                "italic": True,
            },
        )
        self.assertEqual(elem_type, "paragraph")
        p = doc.paragraphs[0]
        self.assertEqual(p.paragraph_format.line_spacing, 1.25)
        self.assertTrue(all(run.bold for run in p.runs))
        self.assertTrue(all(run.italic for run in p.runs))

        from word_mcp.exception import ValidationError

        with self.assertRaises(ValidationError):
            render_element(
                doc,
                {
                    "type": "table",
                    "headers": [],
                    "rows": [["A1", "B1"], ["A2", "B2"]],
                    "style": "NonExistentTableStyleXYZ",
                },
            )

        tbl_type = render_element(
            doc,
            {
                "type": "table",
                "headers": [],
                "rows": [["A1", "B1"], ["A2", "B2"]],
            },
        )
        self.assertEqual(tbl_type, "table")
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(len(doc.tables[0].rows), 2)
        self.assertEqual(doc.tables[0].rows[0].cells[0].text, "A1")
        self.assertEqual(doc.tables[0].rows[1].cells[1].text, "B2")

    def test_render_element_image_references_title_block_and_empty_callout(
        self,
    ) -> None:
        """Test image without width/caption, references without heading, partial title_block, and empty callout."""
        png_bytes = base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
        )
        img_path = os.path.join(self.temp_dir.name, "unit_pixel.png")
        with open(img_path, "wb") as fh:
            fh.write(png_bytes)

        from word_mcp.exception import ValidationError

        doc = Document()
        # Unrecognized alignment fails fast with ValidationError
        with self.assertRaises(ValidationError):
            render_element(
                doc,
                {
                    "type": "image",
                    "path": img_path,
                    "alignment": "unknown_align",
                },
            )

        # Image without width or caption succeeds with default alignment
        res_img = render_element(
            doc,
            {
                "type": "image",
                "path": img_path,
            },
        )
        self.assertEqual(res_img, "image")
        self.assertEqual(len(doc.inline_shapes), 1)

        # Image with caption and valid alignment
        render_element(
            doc,
            {
                "type": "image",
                "path": img_path,
                "caption": "Centered caption",
                "alignment": "center",
            },
        )
        self.assertIn("Centered caption", [p.text for p in doc.paragraphs])

        # References without heading and with partial APA citation dict
        para_before_refs = len(doc.paragraphs)
        res_refs = render_element(
            doc,
            {
                "type": "references",
                "include_heading": False,
                "items": [
                    "Plain string citation.",
                    {"title": "Only Title Entry"},
                ],
            },
        )
        self.assertEqual(res_refs, "references")
        # Exactly 2 reference paragraphs added (no heading paragraph)
        self.assertEqual(len(doc.paragraphs) - para_before_refs, 2)
        self.assertEqual(doc.paragraphs[-2].text, "Plain string citation.")
        self.assertEqual(doc.paragraphs[-1].text, "Only Title Entry.")

        # Partial title_block (empty dict skips title, subtitle, and meta_parts)
        para_before_tb = len(doc.paragraphs)
        res_tb = render_element(doc, {"type": "title_block"})
        self.assertEqual(res_tb, "title_block")
        self.assertEqual(len(doc.paragraphs), para_before_tb)

        # Callout variant with empty text body
        res_callout = render_element(
            doc,
            {"type": "callout", "variant": "note", "title": "Header Only", "text": ""},
        )
        self.assertEqual(res_callout, "callout")
        self.assertEqual(doc.tables[-1].cell(0, 0).text, "Header Only")

    def test_validate_batch_elements_and_invalid_hyperlink_schemes(self) -> None:
        """Test MAX_BATCH_ELEMENTS enforcement, non-dict skipping, and invalid hyperlink rejection."""
        # Exceeding MAX_BATCH_ELEMENTS raises ValueError
        oversized = [{"type": "page_break"}] * (MAX_BATCH_ELEMENTS + 1)
        with self.assertRaises(ValueError):
            validate_batch_elements(oversized)

        # render_elements_batch handles None and skips non-dict items
        doc = Document()
        counts_none, total_none, summary_none = render_elements_batch(doc, None)
        self.assertEqual(counts_none, {})
        self.assertEqual(total_none, 0)
        self.assertEqual(summary_none, "")

        from word_mcp.exception import ValidationError

        with self.assertRaises(ValidationError):
            render_elements_batch(
                doc,
                [  # type: ignore[list-item]
                    "not-a-dict",
                    {"type": "paragraph", "text": "Valid item"},
                ],
            )

        # Invalid URL schemes are rejected by _append_inline_hyperlink
        p = doc.add_paragraph()
        self.assertFalse(_append_inline_hyperlink(p, "XSS", "javascript:alert(1)"))
        self.assertFalse(_append_inline_hyperlink(p, "FTP", "ftp://example.com/file"))
        self.assertEqual(len(p._p.findall(qn("w:hyperlink"))), 0)

        # Rejected link falls back to literal text inside add_inline_formatted_text
        p2 = doc.add_paragraph()
        add_inline_formatted_text(p2, "See [Click](javascript:alert(1)) now.")
        self.assertEqual(len(p2._p.findall(qn("w:hyperlink"))), 0)
        self.assertIn("[Click](javascript:alert(1))", p2.text)
