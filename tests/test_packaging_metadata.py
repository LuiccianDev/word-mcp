"""Packaging metadata must advertise the typed package."""

from __future__ import annotations

import tomllib
from pathlib import Path

from packaging.requirements import Requirement


ROOT = Path(__file__).resolve().parents[1]


def test_package_ships_py_typed_marker() -> None:
    assert (ROOT / "src" / "word_mcp" / "py.typed").is_file()


def test_project_declares_typed_classifier() -> None:
    data = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert "Typing :: Typed" in data["project"]["classifiers"]


def test_docx2pdf_dependency_restricted_to_windows_and_macos() -> None:
    data = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    reqs = [Requirement(dep) for dep in data["project"]["dependencies"]]
    docx2pdf_reqs = [req for req in reqs if req.name.lower() == "docx2pdf"]
    assert len(docx2pdf_reqs) == 1
    marker = docx2pdf_reqs[0].marker
    assert marker is not None
    assert marker.evaluate({"sys_platform": "linux"}) is False
    assert marker.evaluate({"sys_platform": "win32"}) is True
    assert marker.evaluate({"sys_platform": "darwin"}) is True
