"""Repository hygiene files must exist and document the real quality gate."""

from __future__ import annotations

import json
import tomllib
from pathlib import Path

import yaml


ROOT = Path(__file__).resolve().parents[1]


def test_community_health_files_exist() -> None:
    for relative in (
        "CONTRIBUTING.md",
        ".gitattributes",
        ".github/pull_request_template.md",
        ".github/ISSUE_TEMPLATE/bug_report.yml",
        ".github/ISSUE_TEMPLATE/feature_request.yml",
        ".github/ISSUE_TEMPLATE/config.yml",
    ):
        assert (ROOT / relative).is_file(), relative


def test_contributing_documents_quality_gate() -> None:
    body = (ROOT / "CONTRIBUTING.md").read_text(encoding="utf-8")
    for command in (
        "uv sync --all-groups",
        "uv run pytest",
        "uv run ruff check src tests scripts",
        "uv run mypy src",
        "uv run python scripts/sync-tools-reference.py",
    ):
        assert command in body


def test_agents_referenced_metadata_file_exists() -> None:
    agents = (ROOT / "AGENTS.md").read_text(encoding="utf-8")
    assert ".gitattributes" in agents
    assert (ROOT / ".gitattributes").is_file()


def test_workspace_does_not_hide_source_folders() -> None:
    workspace = json.loads(
        (ROOT / "word_mcp.code-workspace").read_text(encoding="utf-8")
    )
    for key in ("files.exclude", "search.exclude"):
        exclude = workspace["settings"][key]
        for folder in ("src", "tests", "skills"):
            assert exclude.get(folder) is not True, (key, folder)


def test_workspace_quality_gate_includes_scripts() -> None:
    workspace = json.loads(
        (ROOT / "word_mcp.code-workspace").read_text(encoding="utf-8")
    )
    tasks = {task["label"]: task for task in workspace["tasks"]["tasks"]}
    assert "scripts/" in tasks["Quality Gate"]["command"]
    assert "scripts/" in tasks["Ruff Check"]["args"]
    assert "scripts/" in tasks["Ruff Format"]["args"]


def test_codeql_ignores_gitattributes_only_changes() -> None:
    body = (ROOT / ".github" / "workflows" / "codeql.yml").read_text(encoding="utf-8")
    assert ".gitattributes" in body


def test_ci_runs_on_contract_and_hygiene_paths() -> None:
    workflow = yaml.safe_load(
        (ROOT / ".github" / "workflows" / "ci.yml").read_text(encoding="utf-8")
    )
    triggers = workflow.get("on", workflow.get(True))
    expected_ignored = {"examples/**", ".gitignore", "LICENSE"}
    must_not_ignore = {"**.md", "docs/**", "skills/**", ".gitattributes"}

    for event in ("push", "pull_request"):
        ignored = set(triggers[event]["paths-ignore"])
        assert ignored == expected_ignored, (event, ignored)
        assert ignored.isdisjoint(must_not_ignore), (event, ignored)


def test_ci_and_pyproject_enforce_coverage_gate() -> None:
    ci_body = (ROOT / ".github" / "workflows" / "ci.yml").read_text(encoding="utf-8")
    assert (
        "uv run pytest --cov=word_mcp --cov-branch "
        "--cov-report=term-missing --cov-fail-under=79"
    ) in ci_body
    assert "GITHUB_STEP_SUMMARY" in ci_body

    pyproject = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    dev_deps = pyproject["dependency-groups"]["dev"]
    assert any(dep.startswith("pytest-cov") for dep in dev_deps)

    coverage_cfg = pyproject["tool"]["coverage"]
    assert coverage_cfg["run"]["branch"] is True
    assert coverage_cfg["run"]["source"] == ["src/word_mcp"]
    assert coverage_cfg["report"]["show_missing"] is True
    assert coverage_cfg["report"]["fail_under"] == 79
