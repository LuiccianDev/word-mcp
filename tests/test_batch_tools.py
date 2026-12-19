"""Tests for batch and composite document building tools."""

import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document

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

    async def test_create_from_markdown_orientation_landscape_and_portrait(
        self,
    ) -> None:
        """Test orientation='landscape' and orientation='portrait' in create_from_markdown."""
        from docx.enum.section import WD_ORIENT

        md = "# Landscape Report\n\n| Col A | Col B |\n|---|---|\n| 1 | 2 |\n"
        result = await batch_tools.create_from_markdown(
            filename=self.doc_path,
            markdown_content=md,
            orientation="landscape",
            margins={"top": 2.0, "bottom": 2.0, "left": 2.5, "right": 2.5},
        )
        self.assertEqual(result["status"], "success")

        doc = Document(self.doc_path)
        section = doc.sections[0]
        self.assertEqual(section.orientation, WD_ORIENT.LANDSCAPE)
        self.assertGreater(section.page_width, section.page_height)

        portrait_path = str(Path(self.temp_dir.name) / "portrait_doc.docx")
        res_portrait = await batch_tools.create_from_markdown(
            filename=portrait_path,
            markdown_content=md,
            orientation="portrait",
        )
        self.assertEqual(res_portrait["status"], "success")

        portrait_doc = Document(portrait_path)
        p_section = portrait_doc.sections[0]
        self.assertEqual(p_section.orientation, WD_ORIENT.PORTRAIT)
        self.assertGreater(p_section.page_height, p_section.page_width)

    async def test_create_from_markdown_rejects_invalid_orientation(self) -> None:
        """Test create_from_markdown rejects unsupported orientation values."""
        result = await batch_tools.create_from_markdown(
            filename=self.doc_path,
            markdown_content="# Invalid Orientation\n",
            orientation="diagonal",
        )
        self.assertEqual(result["status"], "error")
        self.assertIn("portrait", result["message"].lower())

    def test_core_create_from_markdown_orientation_and_settings(self) -> None:
        """Test core_create_from_markdown applies orientation via kwargs and DocumentSettings."""
        from docx.enum.section import WD_ORIENT

        from word_mcp.core.batch import DocumentSettings, core_create_from_markdown

        doc_kw = Document()
        core_create_from_markdown(
            doc_kw,
            "# Heading\n",
            orientation="landscape",
        )
        self.assertEqual(doc_kw.sections[0].orientation, WD_ORIENT.LANDSCAPE)
        self.assertGreater(
            doc_kw.sections[0].page_width, doc_kw.sections[0].page_height
        )

        doc_ds = Document()
        core_create_from_markdown(
            doc_ds,
            "# Heading\n",
            settings=DocumentSettings(orientation="landscape", page_size="a4"),
        )
        self.assertEqual(doc_ds.sections[0].orientation, WD_ORIENT.LANDSCAPE)
        self.assertAlmostEqual(doc_ds.sections[0].page_width.cm, 29.7, places=1)
        self.assertAlmostEqual(doc_ds.sections[0].page_height.cm, 21.0, places=1)

    def test_element_handlers_dispatch_and_unknown_table_style_warning(self) -> None:
        """Test ELEMENT_HANDLERS registry coverage, unknown type error, and table style KeyError logging."""
        from word_mcp.core.batch import (
            ELEMENT_HANDLERS,
            SUPPORTED_ELEMENT_TYPES,
            render_element,
        )

        for elem_type in SUPPORTED_ELEMENT_TYPES:
            self.assertIn(elem_type, ELEMENT_HANDLERS)

        doc = Document()
        with self.assertRaisesRegex(ValueError, "Unknown element type 'nonexistent'"):
            render_element(doc, {"type": "nonexistent"})

        with self.assertLogs("word_mcp.core.batch", level="WARNING") as cm:
            rendered = render_element(
                doc,
                {
                    "type": "table",
                    "headers": ["A"],
                    "rows": [["1"]],
                    "style": "Nonexistent Table Style",
                },
            )
        self.assertEqual(rendered, "table")
        self.assertTrue(
            any("Nonexistent Table Style" in msg for msg in cm.output),
            f"Expected warning about unknown table style, got: {cm.output}",
        )


if __name__ == "__main__":
    unittest.main()
