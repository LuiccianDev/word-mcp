"""Declarative validation boundary for Word document tool parameters.

Provides sandbox-first path validation, lightweight OOXML ZIP preflight checks,
and a unified OperationError boundary decorator for all MCP tools.
"""

from __future__ import annotations

import asyncio
import functools
import inspect
import os
import zipfile
from collections.abc import Awaitable, Callable, Collection, Coroutine, Mapping
from dataclasses import dataclass
from enum import StrEnum
from pathlib import Path
from typing import Any, BinaryIO, Literal, ParamSpec, Protocol, TypeVar, cast, overload

from fastmcp.exceptions import ToolError

from word_mcp.exception.exception_core import (
    ContextualFileNotFoundError,
    DocumentProcessingError,
    FileOperationError,
    ValidationError,
)
from word_mcp.exception.exception_tools import ExceptionTool
from word_mcp.utils.path_redaction import redact_path, sanitize_text
from word_mcp.utils.security import resolve_sandboxed_path


F = TypeVar("F", bound=Callable[..., Any])
P = ParamSpec("P")
R = TypeVar("R")


class _AsyncBoundaryDecorator(Protocol):
    """Typed decorator protocol that wraps sync or async tools into coroutines."""

    @overload
    def __call__(
        self, func: Callable[P, Awaitable[R]]
    ) -> Callable[P, Coroutine[Any, Any, R]]: ...

    @overload
    def __call__(self, func: Callable[P, R]) -> Callable[P, Coroutine[Any, Any, R]]: ...


MAX_ZIP_ENTRIES = 5_000
MAX_UNCOMPRESSED_BYTES = 100 * 1024 * 1024
MAX_SINGLE_ENTRY_BYTES = 50 * 1024 * 1024
MAX_COMPRESSION_RATIO = 100
RATIO_CHECK_THRESHOLD_BYTES = 1024 * 1024
DEFAULT_PATH_ALIASES: dict[str, str] = {"file_path": "filename"}
MAX_IMAGE_BYTES = 25 * 1024 * 1024
IMAGE_HEADER_READ_BYTES = 32
SUPPORTED_IMAGE_FORMATS = "PNG, JPEG, GIF, TIFF, BMP"


class PathAccess(StrEnum):
    """Access policies enforced by the tool boundary before executing tool bodies."""

    DOCX_READ = "docx_read"
    DOCX_WRITE = "docx_write"
    DOCX_CREATE = "docx_create"
    FILE_READ_SHALLOW = "file_read_shallow"
    FILE_WRITE_SHALLOW = "file_write_shallow"
    SANDBOX_FILE_READ = "sandbox_file_read"
    SANDBOX_FILE_WRITE = "sandbox_file_write"
    SANDBOX_DIR_READ = "sandbox_dir_read"


@dataclass(frozen=True)
class _AccessPolicy:
    kind: Literal["create_file", "read_dir", "read_file"]
    require_docx: bool = False
    check_ooxml: bool = False
    require_writeable: bool = False
    max_bytes: int | None = None


_ACCESS_POLICIES: dict[PathAccess, _AccessPolicy] = {
    PathAccess.DOCX_READ: _AccessPolicy(
        kind="read_file", require_docx=True, check_ooxml=True
    ),
    PathAccess.DOCX_WRITE: _AccessPolicy(
        kind="read_file", require_docx=True, check_ooxml=True, require_writeable=True
    ),
    PathAccess.DOCX_CREATE: _AccessPolicy(
        kind="create_file", require_docx=True, require_writeable=True
    ),
    PathAccess.FILE_READ_SHALLOW: _AccessPolicy(
        kind="read_file", require_docx=True, max_bytes=MAX_UNCOMPRESSED_BYTES
    ),
    PathAccess.FILE_WRITE_SHALLOW: _AccessPolicy(
        kind="read_file",
        require_docx=True,
        require_writeable=True,
        max_bytes=MAX_UNCOMPRESSED_BYTES,
    ),
    PathAccess.SANDBOX_FILE_READ: _AccessPolicy(
        kind="read_file", max_bytes=MAX_IMAGE_BYTES
    ),
    PathAccess.SANDBOX_FILE_WRITE: _AccessPolicy(
        kind="create_file", require_writeable=True
    ),
    PathAccess.SANDBOX_DIR_READ: _AccessPolicy(kind="read_dir"),
}


@dataclass(frozen=True)
class PathRule:
    """Declarative validation contract for a single tool path parameter."""

    access: PathAccess
    required: bool = True
    many: bool = False
    aliases: tuple[str, ...] = ()
    default_ext: str | None = None
    fallback_from: str | None = None
    fallback_suffix: str | None = None
    fallback_stem_suffix: str | None = None
    check_ooxml: bool | None = None


def _fast_check_ooxml_zip(
    source: Path | BinaryIO, *, display_path: str | Path | None = None
) -> None:
    """Verify OOXML ZIP container structure and decompression bounds."""
    label = (
        redact_path(display_path)
        if display_path is not None
        else (redact_path(source) if isinstance(source, (str, Path)) else "<stream>")
    )
    try:
        # Open ZipFile directly instead of zipfile.is_zipfile so OS sharing/lock
        # PermissionErrors surface as file_operation rather than looking corrupt.
        with zipfile.ZipFile(source, "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                raise DocumentProcessingError(
                    f"Archive '{label}' exceeds maximum entry count ({len(infos)} > {MAX_ZIP_ENTRIES}).",
                    suggestion="Reduce the number of embedded objects in the .docx archive.",
                )
            total_uncompressed = 0
            for info in infos:
                if info.file_size > MAX_SINGLE_ENTRY_BYTES:
                    raise DocumentProcessingError(
                        f"Archive entry '{info.filename}' exceeds maximum uncompressed size ({info.file_size} > {MAX_SINGLE_ENTRY_BYTES}).",
                        suggestion="The document contains an oversized embedded part (potential ZIP bomb).",
                    )
                total_uncompressed += info.file_size
                if total_uncompressed > MAX_UNCOMPRESSED_BYTES:
                    raise DocumentProcessingError(
                        f"Archive '{label}' exceeds maximum total uncompressed size ({total_uncompressed} > {MAX_UNCOMPRESSED_BYTES}).",
                        suggestion="The document exceeds safe uncompressed size limits (potential ZIP bomb).",
                    )
                if info.file_size >= RATIO_CHECK_THRESHOLD_BYTES:
                    compressed = max(1, info.compress_size)
                    if info.file_size / compressed > MAX_COMPRESSION_RATIO:
                        raise DocumentProcessingError(
                            f"Archive entry '{info.filename}' exceeds maximum compression ratio.",
                            suggestion="The document appears to contain an abnormal compression ratio (potential ZIP bomb).",
                        )
            names = {info.filename for info in infos}
    except zipfile.BadZipFile as exc:
        raise DocumentProcessingError(
            f"File '{label}' is not a valid Word document (.docx).",
            suggestion=(
                "The file may be corrupt, encrypted, or a non-.docx format renamed "
                "with a .docx extension. If encrypted, unprotect it first."
            ),
        ) from exc
    except OSError as exc:
        raise FileOperationError(
            f"Could not open document '{label}': {sanitize_text(str(exc))}",
            suggestion=(
                "Ensure the file is not locked by Microsoft Word or another process "
                "and that you have read permissions."
            ),
        ) from exc

    if "word/document.xml" not in names or "[Content_Types].xml" not in names:
        raise DocumentProcessingError(
            f"File '{label}' is not a valid Word document (.docx).",
            suggestion=(
                "Missing required OOXML parts ('word/document.xml' or "
                "'[Content_Types].xml') inside the .docx archive."
            ),
        )


def _find_nearest_existing_ancestor(path: Path) -> Path | None:
    """Return the closest existing ancestor directory or file for ``path``."""
    for ancestor in path.parents:
        if ancestor.exists() or ancestor.is_symlink():
            return ancestor
    return None


def validate_image_header(path: str | Path) -> None:
    """Verify the file begins with a python-docx supported image signature."""
    from docx.image import SIGNATURES

    try:
        with open(path, "rb") as f:
            header = f.read(IMAGE_HEADER_READ_BYTES)
    except OSError as exc:
        raise FileOperationError(
            f"Could not read image file '{path}': {exc}",
            suggestion="Verify the image file exists and has read permissions.",
        ) from exc

    for _cls, offset, signature_bytes in SIGNATURES:
        end = offset + len(signature_bytes)
        if header[offset:end] == signature_bytes:
            return

    raise ValidationError(
        f"File '{path}' is not a supported image format.",
        suggestion=(
            f"Provide a valid image file in one of the supported formats: "
            f"{SUPPORTED_IMAGE_FORMATS}."
        ),
    )


def _check_file_writeable(path_value: str | Path) -> tuple[bool, str]:
    """Check if a file is writeable or can be created without mutating disk."""
    try:
        path = Path(path_value).resolve()
        ancestor = _find_nearest_existing_ancestor(path)
        path_label = redact_path(path)
        if ancestor is None:
            return (
                False,
                f"Parent directory '{redact_path(path.parent)}' does not exist.",
            )
        ancestor_label = redact_path(ancestor)
        if not ancestor.is_dir():
            return False, f"Parent path '{ancestor_label}' is not a directory."
        if not os.access(ancestor, os.W_OK):
            return False, f"Parent directory '{ancestor_label}' is not writeable."
        if path.exists() and not os.access(path, os.W_OK):
            return False, f"File '{path_label}' is not writeable."
        return True, ""
    except Exception as exc:
        return False, sanitize_text(str(exc))


def _normalize_extension(raw_path: str, default_ext: str | None) -> str:
    if not default_ext or not raw_path.strip() or "\x00" in raw_path:
        return raw_path
    ext = default_ext if default_ext.startswith(".") else f".{default_ext}"
    if not raw_path.lower().endswith(ext.lower()):
        return f"{raw_path}{ext}"
    return raw_path


def _ensure_writeable(resolved: Path) -> None:
    ok, err = _check_file_writeable(resolved)
    if not ok:
        raise FileOperationError(
            f"Cannot write to file: {err}",
            suggestion=(
                "Ensure the file is not open in Microsoft Word, verify write permissions, "
                "and check that the target directory exists and is within WORD_MCP_DIRS."
            ),
        )


def get_active_tool_mode() -> str:
    """Return the active tool mode ('compound' or 'full'), falling back safely to 'compound'."""
    from word_mcp.tools.register_tools import get_tool_mode

    try:
        return get_tool_mode()
    except ValueError:
        return "compound"


def _missing_docx_suggestion() -> str:
    """Return a mode-appropriate suggestion when a target .docx file does not exist."""
    if get_active_tool_mode() == "full":
        return (
            "Verify the path with list_available_documents, or create the document "
            "first using create_document or build_document."
        )
    return (
        "Verify the path with word_document (action='list'), or create the document "
        "first using word_document (action='create') or build_document."
    )


def _require_docx_suffix(resolved: Path, param_name: str, is_existing: bool) -> None:
    if resolved.suffix.lower() != ".docx":
        hint = (
            "Provide a path ending in '.docx'. Legacy '.doc' files must be "
            "converted to '.docx' before editing."
            if is_existing
            else "Provide a path ending in '.docx'."
        )
        raise ValidationError(
            f"File '{redact_path(resolved)}' is not a .docx document.",
            suggestion=hint,
            details={"param": param_name},
        )


def _validate_create_file(
    resolved: Path, policy: _AccessPolicy, param_name: str
) -> Path:
    """Validate preconditions for creating or overwriting a file without creating directories."""
    if policy.require_docx:
        _require_docx_suffix(resolved, param_name, is_existing=False)
    if resolved.exists() and resolved.is_dir():
        raise ValidationError(
            f"Path '{redact_path(resolved)}' is a directory.",
            suggestion=f"Provide a file path rather than a directory for '{param_name}'.",
            details={"param": param_name},
        )
    if policy.require_writeable:
        _ensure_writeable(resolved)
    return resolved


def _validate_read_dir(resolved: Path) -> Path:
    """Validate preconditions for reading an existing directory."""
    label = redact_path(resolved)
    if not resolved.exists():
        raise ContextualFileNotFoundError(
            f"Directory '{label}' does not exist.",
            suggestion="Verify the directory path exists within WORD_MCP_DIRS.",
        )
    if not resolved.is_dir():
        raise ValidationError(
            f"Path '{label}' is not a directory.",
            suggestion="Provide an existing directory path within WORD_MCP_DIRS.",
        )
    return resolved


def _validate_read_file(
    resolved: Path,
    policy: _AccessPolicy,
    param_name: str,
    *,
    check_ooxml: bool | None = None,
) -> Path:
    """Validate preconditions for reading or modifying an existing file."""
    label = redact_path(resolved)
    if not resolved.exists():
        suggestion = (
            _missing_docx_suggestion()
            if policy.require_docx
            else "Verify the file path exists within WORD_MCP_DIRS."
        )
        raise ContextualFileNotFoundError(
            f"File '{label}' does not exist.",
            suggestion=suggestion,
        )

    if not resolved.is_file():
        raise ValidationError(
            f"Path '{label}' is not a regular file.",
            suggestion=f"Provide a valid file path within WORD_MCP_DIRS for '{param_name}'.",
            details={"param": param_name},
        )

    if policy.require_docx:
        _require_docx_suffix(resolved, param_name, is_existing=True)

    if policy.max_bytes is not None:
        try:
            file_size = resolved.stat().st_size
        except OSError as exc:
            raise FileOperationError(
                f"Could not inspect file '{resolved}': {exc}",
                suggestion="Verify the file exists and has read permissions.",
            ) from exc
        if file_size > policy.max_bytes:
            raise DocumentProcessingError(
                f"File '{resolved}' exceeds maximum allowed size ({file_size} > {policy.max_bytes} bytes).",
                suggestion=(
                    f"Use a file smaller than {policy.max_bytes // (1024 * 1024)} MiB "
                    f"for '{param_name}'."
                ),
                details={
                    "param": param_name,
                    "size_bytes": file_size,
                    "max_bytes": policy.max_bytes,
                },
            )

    should_check_ooxml = policy.check_ooxml if check_ooxml is None else check_ooxml
    if should_check_ooxml:
        _fast_check_ooxml_zip(resolved)

    if policy.require_writeable:
        _ensure_writeable(resolved)

    return resolved


def validate_path(
    raw_path: Any,
    access: PathAccess,
    *,
    param_name: str = "filename",
    default_ext: str | None = None,
    check_ooxml: bool | None = None,
) -> Path:
    """Enforce sandbox containment, file/dir preconditions, and fast OOXML checks."""
    if not isinstance(raw_path, str):
        raise ValidationError(
            f"Parameter '{param_name}' must be a string path.",
            suggestion=f"Provide a valid file path string for '{param_name}'.",
            details={"param": param_name},
        )

    candidate = _normalize_extension(raw_path, default_ext)
    # Sandbox check runs first so out-of-sandbox paths never leak filesystem existence.
    resolved = resolve_sandboxed_path(candidate, param_name=param_name)
    policy = _ACCESS_POLICIES[access]

    if policy.kind == "create_file":
        return _validate_create_file(resolved, policy, param_name)
    if policy.kind == "read_dir":
        return _validate_read_dir(resolved)
    return _validate_read_file(resolved, policy, param_name, check_ooxml=check_ooxml)


def _validate_docx_path(path_str: str) -> dict[str, Any] | None:
    """Validate DOCX_READ preconditions; returns canonical OperationError dict or None."""
    try:
        validate_path(path_str, PathAccess.DOCX_READ, param_name="filename")
        return None
    except Exception as exc:
        return ExceptionTool.handle_error(
            exc, filename=redact_path(path_str), operation="validate document"
        )


def _extract_primary_hint(
    sig: inspect.Signature,
    primary_path_param: str,
    rules: dict[str, PathRule],
    args: tuple[Any, ...],
    kwargs: dict[str, Any],
) -> str | None:
    """Extract best-effort filename for error context before validation raises."""
    candidates = [primary_path_param]
    if primary_path_param in rules:
        candidates.extend(rules[primary_path_param].aliases)
    param_names = list(sig.parameters.keys())
    for name in candidates:
        if name in kwargs:
            kw_val = kwargs[name]
            if isinstance(kw_val, str) and kw_val:
                return kw_val
        if name in param_names:
            idx = param_names.index(name)
            if idx < len(args):
                arg_val = args[idx]
                if isinstance(arg_val, str) and arg_val:
                    return arg_val
    return None


def _merge_alias_value(
    normalized: dict[str, Any],
    canonical: str,
    alias: str,
    alias_val: Any,
    *,
    allow_equal: bool,
) -> None:
    """Merge a single alias value into ``normalized`` or raise ``ValidationError``."""
    if not allow_equal:
        if canonical in normalized:
            raise ValidationError(
                f"Provide either '{canonical}' or '{alias}', not both.",
                suggestion=f"Use '{canonical}' as the canonical parameter.",
            )
        normalized[canonical] = alias_val
        return

    if alias_val is None:
        return

    primary_val = normalized.get(canonical)
    if primary_val is None or primary_val == "":
        normalized[canonical] = alias_val
        return

    if alias_val != "" and str(primary_val) != str(alias_val):
        raise ValidationError(
            f"Provide either '{canonical}' or '{alias}', not both with different values.",
            suggestion=f"Use '{canonical}' as the canonical path parameter.",
        )


def normalize_param_aliases(
    params: Mapping[str, Any],
    alias_to_canonical: Mapping[str, str],
    *,
    valid_names: Collection[str] | None = None,
    allow_equal: bool = False,
) -> dict[str, Any]:
    """Normalize parameter aliases onto canonical names and detect conflicts."""
    normalized = dict(params)
    for alias, canonical in alias_to_canonical.items():
        if alias not in normalized:
            continue
        if valid_names is not None and (
            canonical not in valid_names or alias in valid_names
        ):
            continue
        alias_val = normalized.pop(alias)
        _merge_alias_value(
            normalized,
            canonical,
            alias,
            alias_val,
            allow_equal=allow_equal,
        )
    return normalized


def _resolve_rule_value(
    param_name: str,
    rule: PathRule,
    arguments: dict[str, Any],
    extra_kwargs: dict[str, Any],
) -> Any:
    """Resolve parameter value from canonical param, aliases, or fallback."""
    candidate_params: dict[str, Any] = {param_name: arguments.get(param_name)}
    for alias in rule.aliases:
        if alias in arguments and arguments[alias] is not None:
            candidate_params[alias] = arguments[alias]
        elif alias in extra_kwargs and extra_kwargs[alias] is not None:
            candidate_params[alias] = extra_kwargs[alias]

    alias_map = {alias: param_name for alias in rule.aliases}
    normalized = normalize_param_aliases(
        candidate_params,
        alias_map,
        allow_equal=True,
    )
    primary_val = normalized.get(param_name)

    if primary_val is None and rule.fallback_from:
        fallback_val = arguments.get(rule.fallback_from)
        if isinstance(fallback_val, str) and fallback_val.strip():
            fallback_path = Path(fallback_val)
            stem_suffix = rule.fallback_stem_suffix or ""
            suffix = (
                rule.fallback_suffix
                if rule.fallback_suffix is not None
                else fallback_path.suffix
            )
            primary_val = str(
                fallback_path.with_name(f"{fallback_path.stem}{stem_suffix}{suffix}")
            )

    return primary_val


def _extract_external_aliases(
    sig: inspect.Signature,
    rules: dict[str, PathRule],
    kwargs: dict[str, Any],
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Separate keyword aliases not declared in ``sig`` from bindable call kwargs."""
    call_kwargs = dict(kwargs)
    extra_kwargs: dict[str, Any] = {}
    for rule in rules.values():
        for alias in rule.aliases:
            if alias in call_kwargs and alias not in sig.parameters:
                extra_kwargs[alias] = call_kwargs.pop(alias)
    return call_kwargs, extra_kwargs


def _validate_rule_many(param_name: str, rule: PathRule, raw_val: Any) -> list[str]:
    """Validate a non-empty list of paths against ``rule``."""
    if not isinstance(raw_val, list) or not raw_val:
        raise ValidationError(
            f"Parameter '{param_name}' must be a non-empty list of file paths.",
            suggestion=f"Provide one or more valid paths in '{param_name}'.",
            details={"param": param_name},
        )
    return [
        str(
            validate_path(
                item,
                rule.access,
                param_name=param_name,
                default_ext=rule.default_ext,
                check_ooxml=rule.check_ooxml,
            )
        )
        for item in raw_val
    ]


def _apply_path_rule(
    param_name: str,
    rule: PathRule,
    bound_arguments: dict[str, Any],
    extra_kwargs: dict[str, Any],
    sig_parameters: Mapping[str, inspect.Parameter] | None = None,
) -> str | None:
    """Resolve and validate a single ``PathRule``, updating ``bound_arguments`` in place."""
    raw_val = _resolve_rule_value(param_name, rule, bound_arguments, extra_kwargs)
    if raw_val is None:
        if rule.required:
            raise ValidationError(
                f"Missing required parameter '{param_name}'.",
                suggestion=f"Provide a valid path for '{param_name}'.",
                details={"param": param_name},
            )
        return None

    if rule.many:
        bound_arguments[param_name] = _validate_rule_many(param_name, rule, raw_val)
        return None

    resolved = validate_path(
        raw_val,
        rule.access,
        param_name=param_name,
        default_ext=rule.default_ext,
        check_ooxml=rule.check_ooxml,
    )
    resolved_str = str(resolved)
    if param_name in bound_arguments or (
        sig_parameters is not None and param_name in sig_parameters
    ):
        bound_arguments[param_name] = resolved_str
    for alias in rule.aliases:
        if alias in bound_arguments:
            bound_arguments[alias] = None
    return resolved_str


def _prepare_boundary_call(
    sig: inspect.Signature,
    rules: dict[str, PathRule],
    primary_path_param: str,
    args: tuple[Any, ...],
    kwargs: dict[str, Any],
) -> tuple[tuple[Any, ...], dict[str, Any], str | None]:
    """Bind arguments, normalize aliases, and validate all configured path rules."""
    call_kwargs, extra_kwargs = _extract_external_aliases(sig, rules, kwargs)
    bound = sig.bind_partial(*args, **call_kwargs)
    bound.apply_defaults()
    primary_hint = _extract_primary_hint(sig, primary_path_param, rules, args, kwargs)

    for param_name, rule in rules.items():
        resolved_str = _apply_path_rule(
            param_name, rule, bound.arguments, extra_kwargs, sig.parameters
        )
        if param_name == primary_path_param and resolved_str is not None:
            primary_hint = resolved_str

    return bound.args, bound.kwargs, primary_hint


def _handle_boundary_error(
    exc: Exception,
    *,
    sig: inspect.Signature,
    primary_path_param: str,
    rules: dict[str, PathRule],
    op_name: str,
    primary: str | None,
    args: tuple[Any, ...],
    kwargs: dict[str, Any],
) -> dict[str, Any]:
    """Build a canonical OperationError payload using the best available path context."""
    if primary is None:
        primary = _extract_primary_hint(sig, primary_path_param, rules, args, kwargs)
    return ExceptionTool.handle_error(exc, filename=primary, operation=op_name)


def _wrap_async_tool(
    func: F,
    sig: inspect.Signature,
    rules: dict[str, PathRule],
    primary_path_param: str,
    op_name: str,
    *,
    offload_to_thread: bool = True,
) -> F:
    """Wrap an async tool function with boundary validation and error handling."""

    @functools.wraps(func)
    async def async_wrapper(*args: Any, **kwargs: Any) -> Any:
        primary: str | None = None
        try:
            if offload_to_thread:
                call_args, call_kwargs, primary = await asyncio.to_thread(
                    _prepare_boundary_call, sig, rules, primary_path_param, args, kwargs
                )
            else:
                call_args, call_kwargs, primary = _prepare_boundary_call(
                    sig, rules, primary_path_param, args, kwargs
                )
            return await func(*call_args, **call_kwargs)
        except ToolError:
            raise
        except Exception as exc:
            return _handle_boundary_error(
                exc,
                sig=sig,
                primary_path_param=primary_path_param,
                rules=rules,
                op_name=op_name,
                primary=primary,
                args=args,
                kwargs=kwargs,
            )

    return cast(F, async_wrapper)


def _wrap_offloaded_sync_tool(
    func: Callable[..., Any],
    sig: inspect.Signature,
    rules: dict[str, PathRule],
    primary_path_param: str,
    op_name: str,
) -> Callable[..., Coroutine[Any, Any, Any]]:
    """Wrap a sync tool function so preflight and execution run in a worker thread."""

    @functools.wraps(func)
    async def offloaded_wrapper(*args: Any, **kwargs: Any) -> Any:
        def _run_sync() -> Any:
            primary: str | None = None
            try:
                call_args, call_kwargs, primary = _prepare_boundary_call(
                    sig, rules, primary_path_param, args, kwargs
                )
                return func(*call_args, **call_kwargs)
            except ToolError:
                raise
            except Exception as exc:
                return _handle_boundary_error(
                    exc,
                    sig=sig,
                    primary_path_param=primary_path_param,
                    rules=rules,
                    op_name=op_name,
                    primary=primary,
                    args=args,
                    kwargs=kwargs,
                )

        return await asyncio.to_thread(_run_sync)

    return offloaded_wrapper


def _wrap_sync_tool(
    func: F,
    sig: inspect.Signature,
    rules: dict[str, PathRule],
    primary_path_param: str,
    op_name: str,
) -> F:
    """Wrap a sync tool function with boundary validation and error handling."""

    @functools.wraps(func)
    def sync_wrapper(*args: Any, **kwargs: Any) -> Any:
        primary: str | None = None
        try:
            call_args, call_kwargs, primary = _prepare_boundary_call(
                sig, rules, primary_path_param, args, kwargs
            )
            return func(*call_args, **call_kwargs)
        except ToolError:
            raise
        except Exception as exc:
            return _handle_boundary_error(
                exc,
                sig=sig,
                primary_path_param=primary_path_param,
                rules=rules,
                op_name=op_name,
                primary=primary,
                args=args,
                kwargs=kwargs,
            )

    return cast(F, sync_wrapper)


@overload
def tool_boundary(
    rules: dict[str, PathRule],
    *,
    operation: str | None = None,
    primary_path_param: str = "filename",
    offload_to_thread: Literal[True] = True,
) -> _AsyncBoundaryDecorator: ...


@overload
def tool_boundary(
    rules: dict[str, PathRule],
    *,
    operation: str | None = None,
    primary_path_param: str = "filename",
    offload_to_thread: Literal[False],
) -> Callable[[F], F]: ...


def tool_boundary(
    rules: dict[str, PathRule],
    *,
    operation: str | None = None,
    primary_path_param: str = "filename",
    offload_to_thread: bool = True,
) -> _AsyncBoundaryDecorator | Callable[[F], F]:
    """Unified preflight, sandbox, normalization, and OperationError boundary decorator."""

    def decorator(func: Callable[..., Any]) -> Callable[..., Any]:
        sig = inspect.signature(func)
        op_name = operation or func.__name__.replace("_", " ")
        if inspect.iscoroutinefunction(func):
            return _wrap_async_tool(
                func,
                sig,
                rules,
                primary_path_param,
                op_name,
                offload_to_thread=offload_to_thread,
            )
        if offload_to_thread:
            return _wrap_offloaded_sync_tool(
                func, sig, rules, primary_path_param, op_name
            )
        return _wrap_sync_tool(func, sig, rules, primary_path_param, op_name)

    return cast(_AsyncBoundaryDecorator | Callable[[F], F], decorator)


@overload
def validate_docx_read(
    param_name: str,
    *,
    operation: str | None = None,
    check_ooxml: bool = False,
    offload_to_thread: Literal[True] = True,
) -> _AsyncBoundaryDecorator: ...


@overload
def validate_docx_read(
    param_name: str,
    *,
    operation: str | None = None,
    check_ooxml: bool = False,
    offload_to_thread: Literal[False],
) -> Callable[[F], F]: ...


def validate_docx_read(
    param_name: str,
    *,
    operation: str | None = None,
    check_ooxml: bool = False,
    offload_to_thread: bool = True,
) -> _AsyncBoundaryDecorator | Callable[[F], F]:
    """Boundary preset for read-only .docx tools."""
    if offload_to_thread:
        return tool_boundary(
            {param_name: PathRule(PathAccess.DOCX_READ, check_ooxml=check_ooxml)},
            operation=operation,
            primary_path_param=param_name,
            offload_to_thread=True,
        )
    return tool_boundary(
        {param_name: PathRule(PathAccess.DOCX_READ, check_ooxml=check_ooxml)},
        operation=operation,
        primary_path_param=param_name,
        offload_to_thread=False,
    )


@overload
def validate_docx_write(
    param_name: str,
    *,
    operation: str | None = None,
    check_ooxml: bool = False,
    offload_to_thread: Literal[True] = True,
) -> _AsyncBoundaryDecorator: ...


@overload
def validate_docx_write(
    param_name: str,
    *,
    operation: str | None = None,
    check_ooxml: bool = False,
    offload_to_thread: Literal[False],
) -> Callable[[F], F]: ...


def validate_docx_write(
    param_name: str,
    *,
    operation: str | None = None,
    check_ooxml: bool = False,
    offload_to_thread: bool = True,
) -> _AsyncBoundaryDecorator | Callable[[F], F]:
    """Boundary preset for read-write .docx tools."""
    if offload_to_thread:
        return tool_boundary(
            {param_name: PathRule(PathAccess.DOCX_WRITE, check_ooxml=check_ooxml)},
            operation=operation,
            primary_path_param=param_name,
            offload_to_thread=True,
        )
    return tool_boundary(
        {param_name: PathRule(PathAccess.DOCX_WRITE, check_ooxml=check_ooxml)},
        operation=operation,
        primary_path_param=param_name,
        offload_to_thread=False,
    )


@overload
def validate_docx_create(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: Literal[True] = True,
) -> _AsyncBoundaryDecorator: ...


@overload
def validate_docx_create(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: Literal[False],
) -> Callable[[F], F]: ...


def validate_docx_create(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: bool = True,
) -> _AsyncBoundaryDecorator | Callable[[F], F]:
    """Boundary preset for creating or overwriting a .docx file."""
    if offload_to_thread:
        return tool_boundary(
            {param_name: PathRule(PathAccess.DOCX_CREATE, default_ext=".docx")},
            operation=operation,
            primary_path_param=param_name,
            offload_to_thread=True,
        )
    return tool_boundary(
        {param_name: PathRule(PathAccess.DOCX_CREATE, default_ext=".docx")},
        operation=operation,
        primary_path_param=param_name,
        offload_to_thread=False,
    )


@overload
def validate_file_read(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: Literal[True] = True,
) -> _AsyncBoundaryDecorator: ...


@overload
def validate_file_read(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: Literal[False],
) -> Callable[[F], F]: ...


def validate_file_read(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: bool = True,
) -> _AsyncBoundaryDecorator | Callable[[F], F]:
    """Boundary preset for shallow read of potentially encrypted .docx files."""
    if offload_to_thread:
        return tool_boundary(
            {param_name: PathRule(PathAccess.FILE_READ_SHALLOW)},
            operation=operation,
            primary_path_param=param_name,
            offload_to_thread=True,
        )
    return tool_boundary(
        {param_name: PathRule(PathAccess.FILE_READ_SHALLOW)},
        operation=operation,
        primary_path_param=param_name,
        offload_to_thread=False,
    )


@overload
def validate_file_write(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: Literal[True] = True,
) -> _AsyncBoundaryDecorator: ...


@overload
def validate_file_write(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: Literal[False],
) -> Callable[[F], F]: ...


def validate_file_write(
    param_name: str,
    *,
    operation: str | None = None,
    offload_to_thread: bool = True,
) -> _AsyncBoundaryDecorator | Callable[[F], F]:
    """Boundary preset for shallow write of potentially encrypted .docx files."""
    if offload_to_thread:
        return tool_boundary(
            {param_name: PathRule(PathAccess.FILE_WRITE_SHALLOW)},
            operation=operation,
            primary_path_param=param_name,
            offload_to_thread=True,
        )
    return tool_boundary(
        {param_name: PathRule(PathAccess.FILE_WRITE_SHALLOW)},
        operation=operation,
        primary_path_param=param_name,
        offload_to_thread=False,
    )
