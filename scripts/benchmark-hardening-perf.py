#!/usr/bin/env python3
"""Performance, memory, and security hardening benchmark for word-mcp.

Captures a reproducible baseline before integrating PR waves and compares
after-integration metrics (latency, peak memory, asyncio loop responsiveness,
and security/contract hardening score).

Usage:
    python scripts/benchmark-hardening-perf.py --save-baseline bench_baseline.json
    python scripts/benchmark-hardening-perf.py --compare bench_baseline.json
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
import platform
import re
import statistics
import subprocess
import sys
import tempfile
import time
import tracemalloc
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Callable


REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))


@dataclass
class PerfMetric:
    name: str
    median_ms: float
    p95_ms: float
    min_ms: float
    peak_kb: float
    iterations: int


@dataclass
class SecurityCheck:
    check_id: str
    passed: bool
    detail: str


def _git_head() -> str:
    try:
        return subprocess.check_output(
            ["git", "rev-parse", "--short", "HEAD"],
            cwd=REPO_ROOT,
            text=True,
        ).strip()
    except Exception:
        return "unknown"


def _git_branch() -> str:
    try:
        return subprocess.check_output(
            ["git", "branch", "--show-current"],
            cwd=REPO_ROOT,
            text=True,
        ).strip()
    except Exception:
        return "unknown"


def _run_timed(name: str, fn: Callable[[], Any], iterations: int) -> PerfMetric:
    # Warm-up pass
    fn()

    samples_ms: list[float] = []
    peak_bytes = 0
    for _ in range(iterations):
        tracemalloc.start()
        t0 = time.perf_counter()
        fn()
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        _, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        samples_ms.append(elapsed_ms)
        if peak > peak_bytes:
            peak_bytes = peak

    ordered = sorted(samples_ms)
    p95_idx = min(len(ordered) - 1, max(0, int(len(ordered) * 0.95) - 1))
    return PerfMetric(
        name=name,
        median_ms=round(statistics.median(samples_ms), 2),
        p95_ms=round(ordered[p95_idx], 2),
        min_ms=round(min(samples_ms), 2),
        peak_kb=round(peak_bytes / 1024.0, 1),
        iterations=iterations,
    )


def _build_large_elements() -> list[dict[str, Any]]:
    elements: list[dict[str, Any]] = []
    for sec in range(1, 21):
        elements.append(
            {
                "type": "heading",
                "text": f"Section {sec}: Engineering Analysis",
                "level": 1,
            }
        )
        for p in range(3):
            elements.append(
                {
                    "type": "paragraph",
                    "text": (
                        f"Paragraph {sec}.{p} containing **bold metrics**, *italic notes*, "
                        f"and benchmark payload data for single-pass throughput validation."
                    ),
                }
            )
        if sec % 5 == 0:
            headers = ["Metric", "Baseline", "Target", "Delta", "Status"]
            rows = [
                [f"Item-{sec}-{r}", f"{r * 1.25:.2f}", f"{r * 0.85:.2f}", "-32%", "OK"]
                for r in range(1, 20)
            ]
            elements.append({"type": "table", "headers": headers, "rows": rows})
    return elements


def _run_perf_suite(sandbox: Path, iterations: int) -> list[PerfMetric]:
    from docx import Document

    from word_mcp.core import (
        apply_table_style,
        core_add_table,
        core_build_document,
        core_find_text,
        core_protect_document,
        core_unprotect_document,
        core_verify_document_protection,
    )
    from word_mcp.tools.document_tools import (
        get_document_outline,
        get_document_text,
        list_available_documents,
    )

    metrics: list[PerfMetric] = []
    elements = _build_large_elements()
    large_doc = sandbox / "bench_large.docx"

    # 1. Single-pass large document build
    def bench_build() -> None:
        doc = Document()
        core_build_document(
            doc,
            title="Benchmark Report",
            author="Benchmark Suite",
            preset="report",
            elements=elements,
        )
        doc.save(str(large_doc))

    metrics.append(_run_timed("build_document_large", bench_build, iterations))

    # 2. Large table creation and OXML styling (50x8)
    table_data = [[f"R{r}C{c}" for c in range(8)] for r in range(50)]

    def bench_table() -> None:
        doc = Document()
        tbl = core_add_table(doc, rows=50, cols=8, data=table_data)
        apply_table_style(
            tbl,
            has_header_row=True,
            border_style="single",
            shading=[["D9E2F3"] * 8] + [[None] * 8 for _ in range(49)],
        )

    metrics.append(_run_timed("table_50x8_build_and_style", bench_table, iterations))

    # 3. Text extraction, outline, and search on large doc
    async def _read_cycle() -> None:
        await get_document_text(str(large_doc))
        await get_document_outline(str(large_doc))

    def bench_read() -> None:
        asyncio.run(_read_cycle())
        doc = Document(str(large_doc))
        core_find_text(doc, "benchmark payload", match_case=False)

    metrics.append(_run_timed("read_text_outline_search", bench_read, iterations))

    # 4. Directory listing over 100 .docx files (pagination)
    list_dir = sandbox / "many_docs"
    list_dir.mkdir(exist_ok=True)
    base_bytes = large_doc.read_bytes()
    for i in range(100):
        (list_dir / f"doc_{i:03d}.docx").write_bytes(base_bytes)

    def bench_list() -> None:
        asyncio.run(
            list_available_documents(directory=str(list_dir), page=1, page_size=20)
        )

    metrics.append(_run_timed("list_documents_100_files", bench_list, iterations))

    # 5. Protection encrypt + verify + unprotect cycle
    prot_doc = sandbox / "bench_protected.docx"

    def bench_protection() -> None:
        prot_doc.write_bytes(base_bytes)
        sidecar = Path(f"{prot_doc}.protection")
        if sidecar.exists():
            sidecar.unlink()
        core_protect_document(str(prot_doc), password="BenchPassword!2026")
        core_verify_document_protection(str(prot_doc), password="BenchPassword!2026")
        core_unprotect_document(str(prot_doc), password="BenchPassword!2026")

    metrics.append(
        _run_timed(
            "protection_encrypt_verify_decrypt",
            bench_protection,
            max(2, iterations // 2),
        )
    )

    # 6. Event-loop max stall while executing async tool boundary
    async def _measure_loop_stall() -> float:
        max_stall = 0.0
        done = False

        async def heartbeat() -> None:
            nonlocal max_stall
            while not done:
                t0 = time.perf_counter()
                await asyncio.sleep(0.005)
                stall = (time.perf_counter() - t0 - 0.005) * 1000.0
                if stall > max_stall:
                    max_stall = stall

        hb_task = asyncio.create_task(heartbeat())
        try:
            for _ in range(3):
                await get_document_text(str(large_doc))
                await get_document_outline(str(large_doc))
        finally:
            done = True
            await hb_task
        return max_stall

    stalls = [
        asyncio.run(_measure_loop_stall()) for _ in range(max(2, iterations // 2))
    ]
    metrics.append(
        PerfMetric(
            name="event_loop_max_stall",
            median_ms=round(statistics.median(stalls), 2),
            p95_ms=round(max(stalls), 2),
            min_ms=round(min(stalls), 2),
            peak_kb=0.0,
            iterations=len(stalls),
        )
    )

    return metrics


def _run_security_audit(sandbox: Path) -> list[SecurityCheck]:
    from word_mcp.core.document_context import document_context
    from word_mcp.tools.document_tools import copy_document, get_document_text
    from word_mcp.utils.security import resolve_sandboxed_path
    from word_mcp.validation.document_validators import PathAccess, validate_path

    checks: list[SecurityCheck] = []

    # S1: Relative path anchoring to WORD_MCP_DIRS
    try:
        resolved = resolve_sandboxed_path("relative_test.docx")
        in_sandbox = Path(resolved).resolve().is_relative_to(sandbox.resolve())
        checks.append(
            SecurityCheck(
                "S1_RELATIVE_PATH_ANCHOR",
                in_sandbox,
                f"Resolved to {'sandbox' if in_sandbox else 'outside sandbox'}",
            )
        )
    except Exception as exc:
        checks.append(
            SecurityCheck(
                "S1_RELATIVE_PATH_ANCHOR", False, f"Raised {type(exc).__name__}"
            )
        )

    # S2: Deferred directory creation (validate_path should not mkdir)
    nested_dir = sandbox / "uncreated_nested_dir"
    nested_file = nested_dir / "deferred.docx"
    try:
        validate_path(str(nested_file), PathAccess.DOCX_CREATE)
        created_early = nested_dir.exists()
        checks.append(
            SecurityCheck(
                "S2_DEFER_DIR_CREATION",
                not created_early,
                "Read-only validation (no early mkdir)"
                if not created_early
                else "Created directory eagerly during validation",
            )
        )
    except Exception as exc:
        checks.append(
            SecurityCheck(
                "S2_DEFER_DIR_CREATION", False, f"Raised {type(exc).__name__}"
            )
        )

    # S3: OOXML ZIP preflight inside document_context
    corrupt_file = sandbox / "corrupt.docx"
    corrupt_file.write_bytes(b"NOT_A_VALID_ZIP_HEADER")
    try:
        with document_context(str(corrupt_file), mode="read"):
            pass
        checks.append(
            SecurityCheck(
                "S3_ZIP_PREFLIGHT_CONTEXT", False, "Opened corrupt file without error"
            )
        )
    except Exception as exc:
        exc_name = type(exc).__name__
        is_domain_err = exc_name in {
            "ValidationError",
            "DocumentProcessingError",
            "SecurityError",
        }
        checks.append(
            SecurityCheck(
                "S3_ZIP_PREFLIGHT_CONTEXT",
                is_domain_err,
                f"Rejected with {exc_name}"
                if is_domain_err
                else f"Leaked raw {exc_name} instead of domain error",
            )
        )

    # S4: Path redaction in error payloads
    outside_target = str(sandbox.parent / "forbidden_secret_dir" / "leak_probe.docx")
    res = asyncio.run(get_document_text(outside_target))
    payload_str = json.dumps(res, default=str) if isinstance(res, dict) else str(res)
    leaked_host = (
        str(sandbox.parent) in payload_str or "forbidden_secret_dir" in payload_str
    )
    checks.append(
        SecurityCheck(
            "S4_PATH_REDACTION_IN_ERRORS",
            not leaked_host,
            "Host path redacted from error payload"
            if not leaked_host
            else "Raw host path exposed in error payload",
        )
    )

    # S5: PBKDF2 >= 600k iterations and .gitignore excludes *.protection
    prot_src = (SRC_DIR / "word_mcp" / "core" / "protection.py").read_text(
        encoding="utf-8"
    )
    iter_matches = [
        int(m.replace("_", ""))
        for m in re.findall(
            r"(?:PBKDF2_ITERATIONS|iterations)\s*=\s*([0-9_]+)", prot_src
        )
    ]
    max_iters = max(iter_matches) if iter_matches else 0
    gitignore = (REPO_ROOT / ".gitignore").read_text(encoding="utf-8")
    has_gitignore = ".protection" in gitignore
    s5_ok = max_iters >= 600_000 and has_gitignore
    checks.append(
        SecurityCheck(
            "S5_PBKDF2_600K_AND_GITIGNORE",
            s5_ok,
            f"PBKDF2={max_iters:,}, .gitignore={'yes' if has_gitignore else 'no'}",
        )
    )

    # S6: manifest.json aligned with default compound mode (9 tools)
    manifest_data = json.loads(
        (REPO_ROOT / "manifest.json").read_text(encoding="utf-8")
    )
    manifest_tools = manifest_data.get("tools", [])
    s6_ok = len(manifest_tools) == 9
    checks.append(
        SecurityCheck(
            "S6_MANIFEST_COMPOUND_MODE",
            s6_ok,
            f"manifest.json declares {len(manifest_tools)} tools (expected 9 for compound mode)",
        )
    )

    # S7: Canonical OperationError envelope
    required_keys = {"status", "error_type", "message", "suggestion", "recoverable"}
    res_dict = (
        res.model_dump()
        if hasattr(res, "model_dump")
        else (res if isinstance(res, dict) else {})
    )
    s7_ok = (
        required_keys.issubset(res_dict.keys()) and res_dict.get("status") == "error"
    )
    checks.append(
        SecurityCheck(
            "S7_CANONICAL_ERROR_ENVELOPE",
            s7_ok,
            "Canonical OperationError keys present"
            if s7_ok
            else f"Missing keys: {sorted(required_keys - set(res_dict.keys()))}",
        )
    )

    # S8: copy_document rejects out-of-sandbox destination
    valid_src = sandbox / "bench_large.docx"
    copy_res = asyncio.run(
        copy_document(str(valid_src), destination_filename=outside_target)
    )
    copy_dict = (
        copy_res.model_dump()
        if hasattr(copy_res, "model_dump")
        else (copy_res if isinstance(copy_res, dict) else {})
    )
    s8_ok = copy_dict.get("status") == "error"
    checks.append(
        SecurityCheck(
            "S8_COPY_DEST_SANDBOX",
            s8_ok,
            "Blocked out-of-sandbox copy destination"
            if s8_ok
            else "Unexpectedly allowed copy outside sandbox",
        )
    )

    return checks


def _render_report(
    report: dict[str, Any], baseline: dict[str, Any] | None = None
) -> str:
    lines: list[str] = []
    meta = report["metadata"]
    lines.append("# word-mcp Benchmark & Hardening Report")
    lines.append("")
    lines.append(
        f"- **Commit:** `{meta['commit']}` (branch `{meta['branch']}`)"
        f" | **Python:** `{meta['python']}` | **OS:** `{meta['os']}`"
    )
    lines.append("")
    lines.append("## 1. Performance & Memory")
    lines.append("")

    base_perf = {m["name"]: m for m in baseline["performance"]} if baseline else {}
    if baseline:
        lines.append(
            "| Benchmark | Baseline (ms) | Current (ms) | Delta | Peak Mem (KB) |"
        )
        lines.append("| :--- | ---: | ---: | ---: | ---: |")
        for m in report["performance"]:
            b = base_perf.get(m["name"])
            if b and b["median_ms"] > 0:
                delta_pct = ((m["median_ms"] - b["median_ms"]) / b["median_ms"]) * 100.0
                delta_str = f"{delta_pct:+.1f}%"
                base_str = f"{b['median_ms']:.2f}"
            else:
                delta_str = "N/A"
                base_str = "N/A"
            lines.append(
                f"| `{m['name']}` | {base_str} | {m['median_ms']:.2f} | {delta_str} | {m['peak_kb']:.1f} |"
            )
    else:
        lines.append(
            "| Benchmark | Median (ms) | P95 (ms) | Min (ms) | Peak Mem (KB) |"
        )
        lines.append("| :--- | ---: | ---: | ---: | ---: |")
        for m in report["performance"]:
            lines.append(
                f"| `{m['name']}` | {m['median_ms']:.2f} | {m['p95_ms']:.2f} | {m['min_ms']:.2f} | {m['peak_kb']:.1f} |"
            )

    lines.append("")
    passed = sum(1 for c in report["security"] if c["passed"])
    total = len(report["security"])
    if baseline:
        base_passed = sum(1 for c in baseline["security"] if c["passed"])
        lines.append(
            f"## 2. Security & Contract Hardening ({passed}/{total} vs Baseline {base_passed}/{total})"
        )
    else:
        lines.append(f"## 2. Security & Contract Hardening ({passed}/{total})")
    lines.append("")

    base_sec = {c["check_id"]: c for c in baseline["security"]} if baseline else {}
    if baseline:
        lines.append("| Check | Baseline | Current | Details |")
        lines.append("| :--- | :---: | :---: | :--- |")
        for c in report["security"]:
            b = base_sec.get(c["check_id"])
            b_st = "PASS" if (b and b["passed"]) else "FAIL"
            c_st = "PASS" if c["passed"] else "FAIL"
            lines.append(f"| `{c['check_id']}` | {b_st} | **{c_st}** | {c['detail']} |")
    else:
        lines.append("| Check | Status | Details |")
        lines.append("| :--- | :---: | :--- |")
        for c in report["security"]:
            st = "PASS" if c["passed"] else "FAIL"
            lines.append(f"| `{c['check_id']}` | **{st}** | {c['detail']} |")

    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Benchmark performance and security hardening for word-mcp."
    )
    parser.add_argument(
        "--iterations",
        type=int,
        default=5,
        help="Timed iterations per benchmark (default: 5)",
    )
    parser.add_argument(
        "--save-baseline", type=Path, help="Save JSON report as baseline file"
    )
    parser.add_argument(
        "--compare", type=Path, help="Compare current run against a saved baseline JSON"
    )
    parser.add_argument(
        "--markdown-out", type=Path, help="Optional path to write Markdown report"
    )
    args = parser.parse_args()

    with tempfile.TemporaryDirectory(prefix="word_mcp_bench_") as tmp:
        sandbox = Path(tmp) / "sandbox"
        sandbox.mkdir()
        os.environ["WORD_MCP_DIRS"] = str(sandbox)

        perf = _run_perf_suite(sandbox, iterations=max(2, args.iterations))
        sec = _run_security_audit(sandbox)

    report = {
        "metadata": {
            "commit": _git_head(),
            "branch": _git_branch(),
            "python": platform.python_version(),
            "os": f"{platform.system()} {platform.release()}",
        },
        "performance": [asdict(m) for m in perf],
        "security": [asdict(c) for c in sec],
    }

    if args.save_baseline:
        args.save_baseline.write_text(json.dumps(report, indent=2), encoding="utf-8")

    baseline_data = None
    if args.compare and args.compare.exists():
        baseline_data = json.loads(args.compare.read_text(encoding="utf-8"))

    md = _render_report(report, baseline=baseline_data)
    print(md)

    if args.markdown_out:
        args.markdown_out.write_text(md, encoding="utf-8")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
