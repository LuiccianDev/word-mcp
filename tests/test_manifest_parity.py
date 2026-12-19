"""The MCPB manifest must match the registered server surface at runtime."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

from word_mcp.server import create_server
from word_mcp.utils.security import get_allowed_directories, resolve_sandboxed_path


ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "manifest.json"


def _manifest() -> dict[str, Any]:
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def _apply_manifest_env(
    monkeypatch: pytest.MonkeyPatch,
    manifest: dict[str, Any],
    directories: list[Path],
) -> None:
    """Apply server.mcp_config.env from manifest.json with expanded directory config."""
    monkeypatch.delenv("WORD_MCP_TOOLS", raising=False)
    monkeypatch.delenv("WORD_MCP_TOOL_MODE", raising=False)
    monkeypatch.delenv("WORD_MCP_DIRS", raising=False)
    monkeypatch.delenv("MCP_ALLOWED_DIRECTORIES", raising=False)

    expanded_dirs = ",".join(str(d) for d in directories)
    env_config: dict[str, str] = manifest["server"]["mcp_config"]["env"]
    for key, value in env_config.items():
        monkeypatch.setenv(
            key, value.replace("${user_config:directory}", expanded_dirs)
        )


@pytest.mark.asyncio
async def test_manifest_tool_list_matches_runtime(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    manifest = _manifest()
    dir_a = tmp_path / "docs_a"
    dir_b = tmp_path / "docs_b"
    dir_a.mkdir()
    dir_b.mkdir()
    _apply_manifest_env(monkeypatch, manifest, [dir_a, dir_b])

    server = create_server()
    runtime_tools = await server.list_tools()

    manifest_names = [tool["name"] for tool in manifest["tools"]]
    runtime_names = [tool.name for tool in runtime_tools]

    assert len(manifest_names) == len(set(manifest_names)) == 9
    assert len(runtime_names) == len(set(runtime_names))
    assert set(manifest_names) == set(runtime_names)


def test_manifest_declares_compound_tool_mode() -> None:
    env = _manifest()["server"]["mcp_config"]["env"]
    assert env["WORD_MCP_TOOLS"] == "compound"


def test_manifest_tool_sections_cover_all_declared_tools() -> None:
    manifest = _manifest()
    manifest_names = [tool["name"] for tool in manifest["tools"]]
    sections: dict[str, list[str]] = manifest["_meta"]["com.luicciandev.word_mcp"][
        "tool_sections"
    ]

    assert sections
    assert all(len(tools) > 0 for tools in sections.values())

    section_tools = [name for tools in sections.values() for name in tools]
    assert len(section_tools) == len(set(section_tools))
    assert set(section_tools) == set(manifest_names)


def test_manifest_directory_config_allows_multiple_paths(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    manifest = _manifest()
    directory_config = manifest["user_config"]["directory"]
    assert directory_config["multiple"] is True

    dir_a = tmp_path / "alpha"
    dir_b = tmp_path / "beta"
    dir_a.mkdir()
    dir_b.mkdir()
    _apply_manifest_env(monkeypatch, manifest, [dir_a, dir_b])

    allowed = get_allowed_directories()
    assert allowed == [str(dir_a.resolve()), str(dir_b.resolve())]
    assert resolve_sandboxed_path(dir_a / "a.docx") == (dir_a / "a.docx").resolve()
    assert resolve_sandboxed_path(dir_b / "b.docx") == (dir_b / "b.docx").resolve()


def test_manifest_uses_console_entry_point() -> None:
    config = _manifest()["server"]["mcp_config"]
    assert "luiccian-word-mcp" in config["args"]
    assert all("server.py" not in argument for argument in config["args"])


def test_manifest_entry_point_is_module_entry() -> None:
    assert _manifest()["server"]["entry_point"] == "src/word_mcp/__main__.py"


def test_manifest_signature_description_is_accurate() -> None:
    tools = {tool["name"]: tool["description"] for tool in _manifest()["tools"]}
    assert "marker" in tools["word_protection"].lower()
