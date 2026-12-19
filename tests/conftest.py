"""Shared fixtures for repository contract tests."""

from __future__ import annotations

import importlib.util
import logging
from collections.abc import Callable, Iterator
from contextlib import AbstractContextManager, contextmanager
from pathlib import Path
from types import ModuleType

import pytest


ROOT = Path(__file__).resolve().parents[1]


def _load_sync_module() -> ModuleType:
    path = ROOT / "scripts" / "sync-tools-reference.py"
    spec = importlib.util.spec_from_file_location("sync_tools_reference", path)
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture(scope="session")
def sync_tools() -> ModuleType:
    return _load_sync_module()


@pytest.fixture(scope="session")
def registered_tools(sync_tools: ModuleType) -> dict[str, object]:
    return sync_tools.registered_tools()


@pytest.fixture(autouse=True)
def _sandbox_tmp_path(
    request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Point WORD_MCP_DIRS at tmp_path for tests that request tmp_path."""
    if "tmp_path" in request.fixturenames:
        tmp_path = request.getfixturevalue("tmp_path")
        monkeypatch.setenv("WORD_MCP_DIRS", str(tmp_path))


class _RecordCaptureHandler(logging.Handler):
    """Lightweight handler that collects emitted LogRecord instances."""

    def __init__(self, records: list[logging.LogRecord]) -> None:
        super().__init__()
        self._records = records

    def emit(self, record: logging.LogRecord) -> None:
        self._records.append(record)


@contextmanager
def _capture_logger(
    logger_name: str, level: int = logging.DEBUG
) -> Iterator[list[logging.LogRecord]]:
    target = logging.getLogger(logger_name)
    records: list[logging.LogRecord] = []
    handler = _RecordCaptureHandler(records)
    handler.setLevel(level)
    orig_level = target.level
    target.setLevel(level)
    target.addHandler(handler)
    try:
        yield records
    finally:
        target.removeHandler(handler)
        target.setLevel(orig_level)


@pytest.fixture
def capture_logger() -> Callable[
    [str, int], AbstractContextManager[list[logging.LogRecord]]
]:
    """Capture LogRecords directly from a named logger regardless of propagate."""
    return _capture_logger
