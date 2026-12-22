"""Isolated unit tests for validation boundary helpers, path policies, and alias resolution."""

from __future__ import annotations

import inspect
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from fastmcp.exceptions import ToolError

from word_mcp.core.document_context import atomic_write_target
from word_mcp.exception.exception_core import (
    ContextualFileNotFoundError,
    DocumentProcessingError,
    FileOperationError,
    SecurityError,
    ValidationError,
)
from word_mcp.tools import batch_tools, document_tools
from word_mcp.tools.compound_tools import ActionSpec
from word_mcp.validation.document_validators import (
    _ACCESS_POLICIES,
    DEFAULT_PATH_ALIASES,
    PathAccess,
    PathRule,
    _apply_path_rule,
    _extract_external_aliases,
    _validate_create_file,
    _validate_read_dir,
    _validate_read_file,
    normalize_param_aliases,
    tool_boundary,
    validate_path,
)


def test_validate_create_file_checks_nearest_ancestor_without_mkdir(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    nested_dir = tmp_path / "new_parent" / "deep"
    target = nested_dir / "report.docx"
    policy = _ACCESS_POLICIES[PathAccess.DOCX_CREATE]

    resolved = _validate_create_file(target, policy, "filename")
    assert resolved == target
    assert not nested_dir.exists()
    assert not (tmp_path / "new_parent").exists()

    with pytest.raises(ValidationError, match="not a .docx"):
        _validate_create_file(nested_dir / "report.txt", policy, "filename")

    existing_dir = tmp_path / "dir.docx"
    existing_dir.mkdir()
    with pytest.raises(ValidationError, match="is a directory"):
        _validate_create_file(existing_dir, policy, "filename")

    blocking_file = tmp_path / "not_a_dir"
    blocking_file.write_text("x", encoding="utf-8")
    with pytest.raises(FileOperationError, match="not a directory"):
        _validate_create_file(blocking_file / "sub" / "doc.docx", policy, "filename")

    monkeypatch.setattr(
        "word_mcp.validation.document_validators.os.access", lambda _p, _m: False
    )
    with pytest.raises(FileOperationError, match="not writeable"):
        _validate_create_file(target, policy, "filename")


def test_validate_read_dir_policy_helper(tmp_path: Path) -> None:
    assert _validate_read_dir(tmp_path) == tmp_path

    missing_dir = tmp_path / "missing_dir"
    with pytest.raises(ContextualFileNotFoundError, match="does not exist"):
        _validate_read_dir(missing_dir)

    regular_file = tmp_path / "file.txt"
    regular_file.write_text("data", encoding="utf-8")
    with pytest.raises(ValidationError, match="not a directory"):
        _validate_read_dir(regular_file)


def test_validate_read_file_policy_helper(tmp_path: Path) -> None:
    docx_policy = _ACCESS_POLICIES[PathAccess.DOCX_READ]
    plain_policy = _ACCESS_POLICIES[PathAccess.SANDBOX_FILE_READ]

    doc_path = tmp_path / "valid.docx"
    Document().save(doc_path)
    assert _validate_read_file(doc_path, docx_policy, "filename") == doc_path

    txt_path = tmp_path / "plain.txt"
    txt_path.write_text("hello", encoding="utf-8")
    assert _validate_read_file(txt_path, plain_policy, "filename") == txt_path

    with pytest.raises(ContextualFileNotFoundError, match="does not exist"):
        _validate_read_file(tmp_path / "absent.docx", docx_policy, "filename")

    folder = tmp_path / "folder.docx"
    folder.mkdir()
    with pytest.raises(ValidationError, match="not a regular file"):
        _validate_read_file(folder, docx_policy, "filename")

    with pytest.raises(ValidationError, match="not a .docx"):
        _validate_read_file(txt_path, docx_policy, "filename")

    corrupt = tmp_path / "corrupt.docx"
    corrupt.write_bytes(b"not-a-zip")
    with pytest.raises(DocumentProcessingError, match="not a valid Word document"):
        _validate_read_file(corrupt, docx_policy, "filename")


@pytest.mark.parametrize(
    ("access", "filename", "default_ext"),
    [
        (PathAccess.DOCX_CREATE, "new_sub/nested/out", ".docx"),
        (PathAccess.SANDBOX_FILE_WRITE, "pdf_sub/nested/out.pdf", ".pdf"),
    ],
)
def test_validate_path_create_policies_do_not_create_directories_on_disk(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    access: PathAccess,
    filename: str,
    default_ext: str,
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    target = tmp_path / filename

    resolved = validate_path(
        str(target), access, param_name="filename", default_ext=default_ext
    )

    assert resolved.parent == target.parent.resolve()
    assert not target.parent.exists()
    assert not (tmp_path / Path(filename).parts[0]).exists()


def test_validate_path_checks_sandbox_before_filesystem(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed = tmp_path / "allowed"
    outside = tmp_path / "outside"
    allowed.mkdir()
    monkeypatch.setenv("WORD_MCP_DIRS", str(allowed))

    with pytest.raises(SecurityError):
        validate_path(
            str(outside / "new_dir" / "secret.docx"),
            PathAccess.DOCX_CREATE,
            default_ext=".docx",
        )
    assert not outside.exists()


@pytest.mark.asyncio
async def test_atomic_write_and_tools_create_new_subdirectories_without_orphans(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))

    # Direct atomic_write_target creates missing parent directories on save.
    atomic_target = tmp_path / "atomic_sub" / "nested" / "file.txt"
    with atomic_write_target(atomic_target) as staged:
        staged.write_text("ok", encoding="utf-8")
    assert atomic_target.read_text(encoding="utf-8") == "ok"

    # build_document into a new subdirectory using file_path alias succeeds.
    built_target = tmp_path / "build_sub" / "nested" / "built_doc"
    build_res = await batch_tools.build_document(
        file_path=str(built_target),
        elements=[{"type": "paragraph", "text": "Hello"}],
    )
    assert build_res["status"] == "success"
    assert Path(build_res["filename"]).is_file()

    # create_document into a new subdirectory succeeds.
    created_target = tmp_path / "create_sub" / "nested" / "created.docx"
    create_res = await document_tools.create_document(str(created_target))
    assert create_res["status"] == "success"
    assert created_target.is_file()

    # Failed secondary validation (invalid elements) leaves no orphan directory.
    orphan_dir = tmp_path / "orphan_sub" / "nested"
    bad_res = await batch_tools.build_document(
        filename=str(orphan_dir / "should_not_exist.docx"),
        elements=[{"type": "unknown_element_type"}],
    )
    assert bad_res["status"] == "error"
    assert bad_res["error_type"] == "validation"
    assert not (tmp_path / "orphan_sub").exists()


def test_normalize_param_aliases_shared_behavior() -> None:
    # Basic alias rewrite.
    rewritten = normalize_param_aliases(
        {"file_path": "doc.docx", "text": "Hi"},
        DEFAULT_PATH_ALIASES,
        valid_names={"filename", "text"},
        allow_equal=False,
    )
    assert rewritten == {"filename": "doc.docx", "text": "Hi"}

    # Skips rewrite when canonical is not in valid_names or alias is a real param.
    untouched = normalize_param_aliases(
        {"file_path": "doc.docx"},
        DEFAULT_PATH_ALIASES,
        valid_names={"other"},
        allow_equal=False,
    )
    assert untouched == {"file_path": "doc.docx"}

    real_alias = normalize_param_aliases(
        {"file_path": "doc.docx"},
        DEFAULT_PATH_ALIASES,
        valid_names={"filename", "file_path"},
        allow_equal=False,
    )
    assert real_alias == {"file_path": "doc.docx"}

    # Strict mode (compound_tools): rejects conflict even when values match.
    with pytest.raises(ValidationError, match="not both"):
        normalize_param_aliases(
            {"filename": "doc.docx", "file_path": "doc.docx"},
            DEFAULT_PATH_ALIASES,
            valid_names={"filename"},
            allow_equal=False,
        )

    # Boundary mode (document_validators): allows identical values, rejects differing ones.
    same = normalize_param_aliases(
        {"filename": "doc.docx", "file_path": "doc.docx"},
        DEFAULT_PATH_ALIASES,
        allow_equal=True,
    )
    assert same == {"filename": "doc.docx"}

    with pytest.raises(ValidationError, match="not both with different values"):
        normalize_param_aliases(
            {"filename": "a.docx", "file_path": "b.docx"},
            DEFAULT_PATH_ALIASES,
            allow_equal=True,
        )


def test_action_spec_bind_and_validate_helpers() -> None:
    async def sample_action(filename: str, count: int = 1) -> dict[str, Any]:
        """Sample action docstring."""
        return {"filename": filename, "count": count}

    spec = ActionSpec.from_handler("sample", sample_action)

    bound = spec.bind_and_validate(
        "word_test", {"file_path": "report.docx", "count": "3"}
    )
    assert bound == {"filename": "report.docx", "count": 3}

    with pytest.raises(ToolError, match="not both"):
        spec.bind_and_validate(
            "word_test", {"filename": "a.docx", "file_path": "a.docx"}
        )

    with pytest.raises(ToolError, match="unknown parameter"):
        spec.bind_and_validate("word_test", {"filename": "a.docx", "extra": 1})

    with pytest.raises(ToolError, match="missing required parameter 'filename'"):
        spec.bind_and_validate("word_test", {})

    with pytest.raises(ToolError, match="Invalid type for 'count'"):
        spec.bind_and_validate("word_test", {"filename": "a.docx", "count": True})


def test_boundary_helpers_and_sync_tool_boundary(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "sync_doc.docx"
    Document().save(doc_path)

    rules = {
        "filename": PathRule(PathAccess.DOCX_READ, aliases=("file_path",)),
    }

    @tool_boundary(rules, operation="sync inspect", offload_to_thread=False)
    def sync_tool(filename: str, fail_mode: str | None = None) -> dict[str, Any]:
        if fail_mode == "tool_error":
            raise ToolError("passthrough sync error")
        if fail_mode == "runtime":
            raise RuntimeError("boom")
        return {"status": "success", "filename": filename}

    assert not inspect.iscoroutinefunction(sync_tool)
    assert list(inspect.signature(sync_tool).parameters) == ["filename", "fail_mode"]

    # External alias extraction helper works in isolation.
    call_kw, extra_kw = _extract_external_aliases(
        inspect.signature(sync_tool), rules, {"file_path": str(doc_path)}
    )
    assert call_kw == {}
    assert extra_kw == {"file_path": str(doc_path)}

    # _apply_path_rule validates list rules as well.
    many_rule = PathRule(PathAccess.DOCX_READ, many=True)
    args_dict: dict[str, Any] = {"files": [str(doc_path)]}
    assert _apply_path_rule("files", many_rule, args_dict, {}) is None
    assert args_dict["files"] == [str(doc_path.resolve())]

    with pytest.raises(ValidationError, match="non-empty list"):
        _apply_path_rule("files", many_rule, {"files": []}, {})

    ok = sync_tool(file_path=str(doc_path))  # type: ignore[call-arg]
    assert ok == {"status": "success", "filename": str(doc_path.resolve())}

    err = sync_tool(filename=str(doc_path), fail_mode="runtime")
    assert err["status"] == "error"
    assert err["message"]

    with pytest.raises(ToolError, match="passthrough sync error"):
        sync_tool(filename=str(doc_path), fail_mode="tool_error")


@pytest.mark.asyncio
async def test_async_tool_boundary_flow_and_error_handling(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))
    doc_path = tmp_path / "async_doc.docx"
    Document().save(doc_path)

    rules = {
        "filename": PathRule(
            PathAccess.DOCX_CREATE, aliases=("file_path",), default_ext=".docx"
        )
    }

    @tool_boundary(rules, operation="async create")
    async def async_tool(
        filename: str | None = None,
        file_path: str | None = None,
        fail_mode: str | None = None,
    ) -> dict[str, Any]:
        if fail_mode == "tool_error":
            raise ToolError("passthrough async error")
        if fail_mode == "value":
            raise ValueError("bad input")
        return {"status": "success", "filename": filename, "file_path": file_path}

    assert inspect.iscoroutinefunction(async_tool)
    assert list(inspect.signature(async_tool).parameters) == [
        "filename",
        "file_path",
        "fail_mode",
    ]

    ok = await async_tool(file_path=str(tmp_path / "future_dir" / "new_doc"))
    assert ok["status"] == "success"
    assert ok["filename"].endswith("new_doc.docx")
    assert ok["file_path"] is None
    assert not (tmp_path / "future_dir").exists()

    conflict = await async_tool(
        filename=str(tmp_path / "a.docx"), file_path=str(tmp_path / "b.docx")
    )
    assert conflict["status"] == "error"
    assert conflict["error_type"] == "validation"

    err = await async_tool(filename=str(doc_path), fail_mode="value")
    assert err["status"] == "error"

    with pytest.raises(ToolError, match="passthrough async error"):
        await async_tool(filename=str(doc_path), fail_mode="tool_error")
