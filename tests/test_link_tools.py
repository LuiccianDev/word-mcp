"""Tests for the hyperlink and bookmark tools in content_tools."""

from collections.abc import Generator
from pathlib import Path

import pytest
from docx import Document

from word_mcp.tools import content_tools


@pytest.fixture
def temp_docx_file(tmp_path: Path) -> Generator[str, None, None]:
    """Create a temporary .docx file for testing."""
    file_path = tmp_path / "test_document.docx"
    doc = Document()
    doc.add_paragraph("First paragraph.")
    doc.save(file_path)
    yield str(file_path)


@pytest.mark.asyncio
async def test_add_bookmark(temp_docx_file: str) -> None:
    """Test adding a bookmark."""
    result = await content_tools.add_bookmark(temp_docx_file, 0, "TestMark")
    assert result["status"] == "success", result.get("message", "Unknown error")
    assert "TestMark" in result["message"]


@pytest.mark.asyncio
async def test_add_hyperlink_url(temp_docx_file: str) -> None:
    """Test adding an external hyperlink."""
    result = await content_tools.add_hyperlink(
        temp_docx_file, 0, "Google", url="https://google.com"
    )
    assert result["status"] == "success", result.get("message", "Unknown error")


@pytest.mark.asyncio
async def test_add_hyperlink_bookmark(temp_docx_file: str) -> None:
    """Test adding an internal hyperlink."""
    await content_tools.add_bookmark(temp_docx_file, 0, "TestMark")
    result = await content_tools.add_hyperlink(
        temp_docx_file, 0, "Go to mark", bookmark="TestMark"
    )
    assert result["status"] == "success", result.get("message", "Unknown error")


@pytest.mark.asyncio
async def test_add_hyperlink_invalid_args(temp_docx_file: str) -> None:
    """Test adding a hyperlink with invalid arguments (both url and bookmark)."""
    result = await content_tools.add_hyperlink(
        temp_docx_file, 0, "Text", url="http", bookmark="mark"
    )
    assert result["status"] == "error"
    assert "exactly one" in result["message"]


def test_core_add_bookmark_unique_ids_and_preexisting_max() -> None:
    """Test repeated bookmark insertions produce unique incrementing IDs."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    from word_mcp.core.links import core_add_bookmark

    doc = Document()
    doc.add_paragraph("First paragraph.")
    doc.add_paragraph("Second paragraph.")

    # Seed an existing bookmark with id=10
    existing = OxmlElement("w:bookmarkStart")
    existing.set(qn("w:id"), "10")
    existing.set(qn("w:name"), "preexisting")
    doc.paragraphs[0]._p.append(existing)

    core_add_bookmark(doc, 0, "bm one")
    core_add_bookmark(doc, 1, "bm two")
    core_add_bookmark(doc, 1, "bm three")

    starts = list(doc.element.iter(qn("w:bookmarkStart")))
    ids = [el.get(qn("w:id")) for el in starts]
    names = [el.get(qn("w:name")) for el in starts]
    assert ids == ["10", "11", "12", "13"]
    assert names == ["preexisting", "bm_one", "bm_two", "bm_three"]


def test_core_add_bookmark_without_weakref_support() -> None:
    """Test core_add_bookmark falls back cleanly when doc cannot be weakly referenced."""
    from docx.oxml.ns import qn

    from word_mcp.core.links import core_add_bookmark

    class _NoWeakRefDoc:
        __slots__ = ("_inner",)

        def __init__(self) -> None:
            self._inner = Document()
            self._inner.add_paragraph("Mock paragraph.")

        @property
        def paragraphs(self):
            return self._inner.paragraphs

        @property
        def element(self):
            return self._inner.element

    mock_doc = _NoWeakRefDoc()
    core_add_bookmark(mock_doc, 0, "first_mark")
    core_add_bookmark(mock_doc, 0, "second_mark")

    starts = list(mock_doc.element.iter(qn("w:bookmarkStart")))
    ids = [el.get(qn("w:id")) for el in starts]
    assert ids == ["0", "1"]
