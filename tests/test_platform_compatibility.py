"""Cross-platform security, script LF output, and CI matrix parity contracts."""

from __future__ import annotations

import importlib.util
import json
import os
import re
import sys
import tomllib
from pathlib import Path
from types import ModuleType
from typing import Any

import pytest
import yaml

from word_mcp.exception.exception_core import SecurityError
from word_mcp.utils import security


ROOT = Path(__file__).resolve().parents[1]


def _load_script(script_name: str, module_name: str) -> ModuleType:
    path = ROOT / "scripts" / script_name
    spec = importlib.util.spec_from_file_location(module_name, path)
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_resolve_sandboxed_path_accepts_different_case_on_macos(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed = tmp_path / "MixedCaseDocs"
    allowed.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))
    monkeypatch.setattr(security.sys, "platform", "darwin")

    candidate = tmp_path / "mixedcasedocs" / "report.docx"
    resolved = security.resolve_sandboxed_path(candidate)
    assert resolved.name == "report.docx"


def test_resolve_sandboxed_path_rejects_sibling_and_traversal_on_macos(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed = tmp_path / "MixedCaseDocs"
    allowed.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))
    monkeypatch.setattr(security.sys, "platform", "darwin")

    with pytest.raises(SecurityError):
        security.resolve_sandboxed_path(tmp_path / "mixedcasedocs_evil" / "report.docx")

    with pytest.raises(SecurityError):
        security.resolve_sandboxed_path(
            tmp_path / "mixedcasedocs" / ".." / "escape.docx"
        )


@pytest.mark.skipif(
    not sys.platform.startswith("linux"),
    reason="Case-sensitive PosixPath rejection applies on Linux filesystems",
)
def test_resolve_sandboxed_path_remains_case_sensitive_on_linux(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed = tmp_path / "MixedCaseDocs"
    allowed.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))

    with pytest.raises(SecurityError):
        security.resolve_sandboxed_path(tmp_path / "mixedcasedocs" / "report.docx")


@pytest.mark.skipif(
    os.name != "posix",
    reason="POSIX double-leading-slash path semantics apply on POSIX platforms",
)
def test_resolve_sandboxed_path_accepts_valid_posix_double_slash_path(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    double_slash_path = f"/{tmp_path}/report.docx"
    assert double_slash_path.startswith("//")

    resolved = security.resolve_sandboxed_path(double_slash_path)
    assert resolved == (tmp_path / "report.docx").resolve()


def test_resolve_sandboxed_path_rejects_unc_and_win32_devices_across_platforms(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    for unsafe in (
        r"\\attacker.example\share\evil.docx",
        "//attacker.example/share/evil.docx",
        r"\\.\pipe\word_mcp_probe",
        r"\\?\C:\temp\evil.docx",
        "//./pipe/word_mcp_probe",
        "//?/C:/temp/evil.docx",
    ):
        with pytest.raises(SecurityError):
            security.resolve_sandboxed_path(unsafe)


def test_windows_rejects_forward_slash_unc_before_resolve(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    monkeypatch.setattr(security.os, "name", "nt")

    def _forbid_resolve(self: Path, strict: bool = False) -> Path:
        raise AssertionError("Path.resolve must not be called for unauthorized UNC")

    monkeypatch.setattr(Path, "resolve", _forbid_resolve)

    with pytest.raises(SecurityError, match="UNC network path"):
        security._reject_unsafe_raw_path(
            "//attacker.example/share/evil.docx",
            [str(tmp_path)],
            "filename",
        )


def test_bump_version_writes_lf_line_endings(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    (tmp_path / "pyproject.toml").write_bytes(
        b'[project]\r\nname = "x"\r\nversion = "1.0.0"\r\n'
    )
    (tmp_path / "manifest.json").write_bytes(b'{\r\n  "version": "1.0.0"\r\n}\r\n')
    (tmp_path / "CHANGELOG.md").write_bytes(
        b"# Changelog\r\n\r\n## [Unreleased]\r\n\r\n- Change\r\n"
    )
    docs = tmp_path / "docs"
    docs.mkdir()
    (docs / "TOOLS.md").write_bytes(
        b"# Tools\r\n\r\n*Last updated: January 2026*\r\n*Version: 1.0.0*\r\n"
    )

    recorded_newlines: list[str | None] = []
    original_write_text = Path.write_text

    def _spy_write_text(
        self: Path,
        data: str,
        encoding: str | None = None,
        errors: str | None = None,
        newline: str | None = None,
    ) -> int:
        recorded_newlines.append(newline)
        return original_write_text(
            self, data, encoding=encoding, errors=errors, newline=newline
        )

    monkeypatch.setattr(Path, "write_text", _spy_write_text)

    _load_script("bump-version.py", "bump_version_lf").bump_files(
        "2.3.4", tmp_path, dry_run=False
    )

    assert len(recorded_newlines) == 4
    assert all(nl == "\n" for nl in recorded_newlines)

    for rel in ("pyproject.toml", "manifest.json", "CHANGELOG.md", "docs/TOOLS.md"):
        raw = (tmp_path / rel).read_bytes()
        assert b"\n" in raw, rel
        assert b"\r\n" not in raw, rel


def test_extract_release_notes_writes_lf_line_endings(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    changelog = tmp_path / "CHANGELOG.md"
    changelog.write_bytes(
        b"# Changelog\r\n\r\n## [2.3.4] - 2026-12-18\r\n\r\n### Fixed\r\n- LF output.\r\n"
    )
    out_file = tmp_path / "release_body.md"

    recorded_newlines: list[str | None] = []
    original_write_text = Path.write_text

    def _spy_write_text(
        self: Path,
        data: str,
        encoding: str | None = None,
        errors: str | None = None,
        newline: str | None = None,
    ) -> int:
        recorded_newlines.append(newline)
        return original_write_text(
            self, data, encoding=encoding, errors=errors, newline=newline
        )

    monkeypatch.setattr(Path, "write_text", _spy_write_text)
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "extract-release-notes.py",
            "--version",
            "2.3.4",
            "--changelog",
            str(changelog),
            "--output",
            str(out_file),
        ],
    )

    _load_script("extract-release-notes.py", "extract_release_notes_lf").main()

    assert recorded_newlines == ["\n"]
    raw = out_file.read_bytes()
    assert b"\n" in raw
    assert b"\r\n" not in raw
    assert b"LF output." in raw


def _ci_workflow() -> dict[str, Any]:
    return yaml.safe_load(
        (ROOT / ".github" / "workflows" / "ci.yml").read_text(encoding="utf-8")
    )


def _extract_matrix_entries(test_job: dict[str, Any]) -> list[tuple[str, str]]:
    matrix = test_job["strategy"]["matrix"]
    entries: list[tuple[str, str]] = []
    if "include" in matrix:
        for item in matrix["include"]:
            os_name = str(item.get("os", test_job.get("runs-on", "")))
            py_ver = str(item["python-version"])
            entries.append((os_name, py_ver))
    else:
        oses = matrix.get("os", [test_job.get("runs-on", "")])
        if isinstance(oses, str):
            oses = [oses]
        for os_name in oses:
            for py_ver in matrix["python-version"]:
                entries.append((str(os_name), str(py_ver)))
    return entries


def test_ci_matrix_covers_all_manifest_platforms_and_pyproject_python_versions() -> (
    None
):
    manifest = json.loads((ROOT / "manifest.json").read_text(encoding="utf-8"))
    pyproject = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    workflow = _ci_workflow()

    test_job = workflow["jobs"]["test"]
    assert test_job["strategy"]["fail-fast"] is False

    entries = _extract_matrix_entries(test_job)
    ci_runners = {os_name for os_name, _ in entries}
    ci_pythons = {py_ver for _, py_ver in entries}

    platform_prefix_map = {
        "linux": "ubuntu-",
        "win32": "windows-",
        "darwin": "macos-",
    }
    declared_platforms = manifest["compatibility"]["platforms"]
    for platform_name in declared_platforms:
        prefix = platform_prefix_map[platform_name]
        assert any(runner.startswith(prefix) for runner in ci_runners), (
            f"Platform '{platform_name}' declared in manifest.json has no matching runner in ci.yml"
        )

    declared_pythons = {
        match.group(1)
        for classifier in pyproject["project"]["classifiers"]
        if (
            match := re.fullmatch(
                r"Programming Language :: Python :: (\d+\.\d+)", classifier
            )
        )
        is not None
    }
    assert declared_pythons, "pyproject.toml must declare Python version classifiers"
    missing_pythons = declared_pythons - ci_pythons
    assert not missing_pythons, (
        f"Python versions declared in pyproject.toml missing from ci.yml: {sorted(missing_pythons)}"
    )

    ubuntu_pythons = {
        py_ver for os_name, py_ver in entries if os_name.startswith("ubuntu-")
    }
    assert declared_pythons <= ubuntu_pythons


def test_ci_separates_quality_job_from_multiplatform_test_matrix() -> None:
    workflow = _ci_workflow()
    jobs = workflow["jobs"]

    assert "quality" in jobs
    quality_job = jobs["quality"]
    assert quality_job["runs-on"] == "ubuntu-latest"
    assert "strategy" not in quality_job
    quality_commands = "\n".join(
        str(step.get("run", "")) for step in quality_job["steps"]
    )
    assert "ruff check" in quality_commands
    assert "ruff format --check" in quality_commands
    assert "mypy src" in quality_commands
    assert "uv build" in quality_commands

    test_job = jobs["test"]
    test_commands = "\n".join(str(step.get("run", "")) for step in test_job["steps"])
    assert "pytest" in test_commands
    assert "ruff" not in test_commands
    assert "mypy" not in test_commands
    assert "uv build" not in test_commands
