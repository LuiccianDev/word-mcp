#!/usr/bin/env python3
"""Synchronize docs/TOOLS.md signature blocks with runtime tool signatures."""

from __future__ import annotations

import ast
import importlib
import inspect
import re
import sys
from collections.abc import Callable
from pathlib import Path
from typing import Annotated, Any, get_args, get_origin


ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
DOC_PATH = ROOT / "docs" / "TOOLS.md"
REGISTER_TOOLS = SRC / "word_mcp" / "tools" / "register_tools.py"

if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

_REGISTRATION_METHODS = {
    "register_read_only",
    "register_write",
    "register_write_idempotent",
    "register_destructive",
    "register_destructive_idempotent",
}

COMPOUND_TABLE_START = "<!-- BEGIN COMPOUND_TOOLS_TABLE -->"
COMPOUND_TABLE_END = "<!-- END COMPOUND_TOOLS_TABLE -->"


def _strip_annotated(annotation: Any) -> Any:
    """Strip outer typing.Annotated wrappers for concise documentation signatures."""
    while get_origin(annotation) is Annotated:
        args = get_args(annotation)
        if not args:
            break
        annotation = args[0]
    return annotation


def registered_tools() -> dict[str, Callable[..., Any]]:
    """Return full-mode tool functions in registration order, keyed by canonical name."""
    tree = ast.parse(REGISTER_TOOLS.read_text(encoding="utf-8"))
    tools: dict[str, Callable[..., Any]] = {}
    for node in ast.walk(tree):
        if not isinstance(node, ast.Call):
            continue
        func = node.func
        method = (
            func.attr if isinstance(func, ast.Attribute) else getattr(func, "id", None)
        )
        if method not in _REGISTRATION_METHODS:
            continue
        if len(node.args) != 1:
            continue
        target = node.args[0]
        if not isinstance(target, ast.Attribute) or not isinstance(
            target.value, ast.Name
        ):
            continue
        module = importlib.import_module(f"word_mcp.tools.{target.value.id}")
        tools[target.attr] = getattr(module, target.attr)
    return tools


def compound_tool_specs() -> tuple[tuple[str, str, dict[str, Callable[..., Any]]], ...]:
    """Return the 9 compound tools with their mode label and action mappings."""
    from word_mcp.tools import batch_tools, compound_tools

    direct_tools: list[tuple[str, str, dict[str, Callable[..., Any]]]] = [
        (
            "build_document",
            "Direct single-pass tool",
            {},
        ),
        (
            "create_from_markdown",
            "Direct single-pass tool",
            {},
        ),
        (
            "batch_add_content",
            "Direct single-pass tool",
            {},
        ),
    ]
    # Keep batch_tools imported so callers can verify direct handlers exist.
    _ = (
        batch_tools.build_document,
        batch_tools.create_from_markdown,
        batch_tools.batch_add_content,
    )
    grouped = [
        (
            spec.name,
            f"Domain dispatcher ({len(spec.actions)} actions)",
            dict(spec.actions),
        )
        for spec in compound_tools._GROUP_SPECS
    ]
    return tuple(direct_tools + grouped)


def render_compound_tools_table() -> str:
    """Render the Markdown reference table for the 9 compound tools and 40 actions."""
    specs = compound_tool_specs()
    total_actions = sum(len(actions) for _, _, actions in specs)
    lines = [
        f"| Tool | Type | Dispatched Actions ({total_actions} total) |",
        "| --- | --- | --- |",
    ]
    for name, kind, actions in specs:
        if not actions:
            action_cell = f"Direct schema (`{name}`)"
        else:
            formatted = []
            for action_name, handler in actions.items():
                fn_name = handler.__name__
                if action_name == fn_name:
                    formatted.append(f"`{action_name}`")
                else:
                    formatted.append(f"`{action_name}` -> `{fn_name}`")
            action_cell = ", ".join(formatted)
        lines.append(f"| `{name}` | {kind} | {action_cell} |")
    return "\n".join(lines)


def _normalize_optional_syntax(rendered: str) -> str:
    """Normalize (typing.)Optional[X] to PEP 604 'X | None' across Python 3.11-3.14."""
    markers = ("typing.Optional[", "Optional[")
    changed = True
    while changed:
        changed = False
        for marker in markers:
            start = rendered.find(marker)
            if start == -1:
                continue
            inner_start = start + len(marker)
            depth = 1
            pos = inner_start
            while pos < len(rendered) and depth > 0:
                ch = rendered[pos]
                if ch == "[":
                    depth += 1
                elif ch == "]":
                    depth -= 1
                pos += 1
            if depth == 0:
                inner = rendered[inner_start : pos - 1]
                rendered = f"{rendered[:start]}{inner} | None{rendered[pos:]}"
                changed = True
                break
    return rendered


def canonical_signature(fn: Callable[..., Any]) -> str:
    """Render a stable single-line signature for documentation."""
    sig = inspect.signature(fn, eval_str=True)
    cleaned_params = [
        param.replace(annotation=_strip_annotated(param.annotation))
        if param.annotation is not inspect.Parameter.empty
        else param
        for param in sig.parameters.values()
    ]
    cleaned_sig = sig.replace(parameters=cleaned_params)
    rendered = f"{fn.__name__}{cleaned_sig}"
    rendered = re.sub(r"(?<!typing\.)\bAny\b", "typing.Any", rendered)
    rendered = re.sub(r"(?<!typing\.)\bAnnotated\b", "typing.Annotated", rendered)
    return _normalize_optional_syntax(rendered)


def render_signature_block(fn: Callable[..., Any]) -> str:
    return f"```python\n{canonical_signature(fn)}\n```"


def sync_tools_reference(doc_path: Path = DOC_PATH) -> int:
    """Synchronize the compound tools table and all full-mode signature blocks."""
    text = doc_path.read_text(encoding="utf-8")
    updated = 0

    table_pattern = re.compile(
        rf"({re.escape(COMPOUND_TABLE_START)}\n)(?:.*?\n)?({re.escape(COMPOUND_TABLE_END)})",
        re.DOTALL,
    )
    rendered_table = render_compound_tools_table()
    text, table_count = table_pattern.subn(
        lambda match: f"{match.group(1)}{rendered_table}\n{match.group(2)}",
        text,
        count=1,
    )
    updated += table_count

    for name, fn in registered_tools().items():
        pattern = re.compile(
            rf"(^### `{re.escape(name)}`\n\n)(?:```python\n.*?\n```\n\n)?",
            re.MULTILINE | re.DOTALL,
        )
        text, count = pattern.subn(
            lambda match: f"{match.group(1)}{render_signature_block(fn)}\n\n",
            text,
            count=1,
        )
        updated += count
    if updated:
        doc_path.write_text(text, encoding="utf-8", newline="\n")
    return updated


def main() -> int:
    updated = sync_tools_reference()
    print(f"Updated {updated} tool signature block(s) in {DOC_PATH.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
