"""Packaging metadata must advertise typing, bounded dependencies, and CI parity."""

from __future__ import annotations

import re
import tomllib
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
PYTHON_CLASSIFIER_RE = re.compile(r"^Programming Language :: Python :: (\d+\.\d+)$")
CI_INLINE_MATRIX_RE = re.compile(r"^\s*python-version:\s*\[([^\]]+)\]", re.MULTILINE)
CI_BLOCK_MATRIX_RE = re.compile(
    r"^\s*python-version:\s*\n((?:\s*-\s*['\"]?\d+\.\d+['\"]?\s*\n?)+)",
    re.MULTILINE,
)
VERSION_TOKEN_RE = re.compile(r"['\"]?(\d+\.\d+)['\"]?")


def _extract_python_classifiers(pyproject_text: str) -> list[str]:
    data = tomllib.loads(pyproject_text)
    versions: list[str] = []
    for classifier in data["project"].get("classifiers", []):
        match = PYTHON_CLASSIFIER_RE.match(classifier)
        if match:
            versions.append(match.group(1))
    return versions


def _extract_ci_python_matrix(workflow_text: str) -> list[str]:
    inline_match = CI_INLINE_MATRIX_RE.search(workflow_text)
    if inline_match:
        return VERSION_TOKEN_RE.findall(inline_match.group(1))

    block_match = CI_BLOCK_MATRIX_RE.search(workflow_text)
    if block_match:
        return VERSION_TOKEN_RE.findall(block_match.group(1))

    include_matches = re.findall(
        r"^\s+python-version:\s*[\"']?(3\.\d+)[\"']?\s*$",
        workflow_text,
        flags=re.MULTILINE,
    )
    if include_matches:
        return sorted(
            set(include_matches), key=lambda v: tuple(int(p) for p in v.split("."))
        )

    raise AssertionError("Could not locate matrix.python-version in CI workflow")


def _assert_python_versions_match(pyproject_text: str, workflow_text: str) -> None:
    classifier_versions = _extract_python_classifiers(pyproject_text)
    ci_versions = _extract_ci_python_matrix(workflow_text)
    assert classifier_versions, "No Python 3.X classifiers found in pyproject.toml"
    assert ci_versions, "No Python versions found in CI workflow matrix"
    assert classifier_versions == ci_versions, (
        f"Python version classifiers in pyproject.toml ({classifier_versions}) "
        f"must match matrix.python-version in .github/workflows/ci.yml ({ci_versions})"
    )


def test_package_ships_py_typed_marker() -> None:
    assert (ROOT / "src" / "word_mcp" / "py.typed").is_file()


def test_project_declares_typed_classifier() -> None:
    data = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert "Typing :: Typed" in data["project"]["classifiers"]


def test_direct_dependencies_have_upper_bounds_and_no_exact_pins() -> None:
    data = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    dependencies = data["project"]["dependencies"]
    assert dependencies
    for spec in dependencies:
        assert "==" not in spec, f"Avoid exact version pins in dependencies: {spec}"
        assert "<" in spec, f"Direct runtime dependency missing upper bound: {spec}"


def test_build_backend_has_upper_bound() -> None:
    data = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    requires = data["build-system"]["requires"]
    hatchling_specs = [spec for spec in requires if spec.startswith("hatchling")]
    assert hatchling_specs, "hatchling must be declared in [build-system].requires"
    for spec in hatchling_specs:
        assert ">=" in spec and "<" in spec, (
            f"Build backend must declare lower and upper version bounds: {spec}"
        )


def test_python_classifiers_match_ci_matrix() -> None:
    pyproject_text = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    workflow_text = (ROOT / ".github" / "workflows" / "ci.yml").read_text(
        encoding="utf-8"
    )
    _assert_python_versions_match(pyproject_text, workflow_text)


def test_python_classifier_mismatch_is_detected() -> None:
    pyproject_text = (
        "[project]\n"
        "classifiers = [\n"
        '    "Programming Language :: Python :: 3.11",\n'
        '    "Programming Language :: Python :: 3.14",\n'
        '    "Programming Language :: Python :: 3.15",\n'
        "]\n"
    )
    workflow_text = '      matrix:\n        python-version: ["3.11", "3.14"]\n'
    try:
        _assert_python_versions_match(pyproject_text, workflow_text)
    except AssertionError as exc:
        assert "3.15" in str(exc)
    else:
        raise AssertionError("Expected mismatch between classifiers and CI matrix")
