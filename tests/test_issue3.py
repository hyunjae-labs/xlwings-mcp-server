"""Regression tests for GitHub issue #3 (client compatibility fixes in 1.0.5).

These tests do not need Excel: they only start the server process and
inspect configuration, logging and the stdio channel.
"""
import json
import logging
import os
import pathlib
import re
import subprocess
import sys

import pytest

SRC = pathlib.Path(__file__).resolve().parents[1] / "src" / "xlwings_mcp"


# Item 1: EXCEL_MCP_VISIBLE is the default for open_workbook(visible=None)
@pytest.mark.parametrize(
    "env, arg, expected",
    [
        (None, None, False),
        ("true", None, True),
        ("1", None, True),
        ("false", None, False),
        ("true", False, False),  # explicit argument wins
        (None, True, True),
    ],
)
def test_resolve_visible(monkeypatch, env, arg, expected):
    from xlwings_mcp.session import resolve_visible

    if env is None:
        monkeypatch.delenv("EXCEL_MCP_VISIBLE", raising=False)
    else:
        monkeypatch.setenv("EXCEL_MCP_VISIBLE", env)
    assert resolve_visible(arg) is expected


def test_open_workbook_tool_visible_defaults_to_none():
    import inspect
    from xlwings_mcp import server

    fn = getattr(server.open_workbook, "fn", server.open_workbook)
    assert inspect.signature(fn).parameters["visible"].default is None


# Item 6: log messages are ASCII and the log file is UTF-8 with errors="replace"
def test_log_and_print_calls_are_ascii():
    offenders = []
    pattern = re.compile(r"(logger\.\w+|print)\(")
    for path in SRC.rglob("*.py"):
        for lineno, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            if pattern.search(line) and any(ord(c) > 127 for c in line):
                offenders.append(f"{path.name}:{lineno}")
    assert offenders == []


def test_file_log_handler_is_utf8_safe():
    from xlwings_mcp import server  # noqa: F401  (configures logging)

    from logging.handlers import RotatingFileHandler

    handlers = [h for h in logging.getLogger().handlers if isinstance(h, RotatingFileHandler)]
    for h in handlers:
        assert h.encoding.lower().replace("-", "") == "utf8"
        assert h.errors == "replace"


# Items 3 and 7: stdout carries only JSON-RPC, and ids keep their JSON type
def test_stdio_stdout_is_pure_jsonrpc_and_ids_keep_type(tmp_path):
    requests = [
        {"jsonrpc": "2.0", "id": "1", "method": "initialize",
         "params": {"protocolVersion": "2025-06-18", "capabilities": {},
                    "clientInfo": {"name": "test", "version": "0"}}},
        {"jsonrpc": "2.0", "method": "notifications/initialized"},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
        {"jsonrpc": "2.0", "id": "abc", "method": "ping"},
    ]
    env = dict(os.environ, EXCEL_MCP_LOG_DIR=str(tmp_path), PYTHONIOENCODING="cp1252")
    proc = subprocess.Popen(
        [sys.executable, "-m", "xlwings_mcp"],
        stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env,
    )
    try:
        for r in requests:
            proc.stdin.write((json.dumps(r) + "\n").encode())
        proc.stdin.flush()
        messages = []
        while len(messages) < 3:
            line = proc.stdout.readline()
            assert line, "server closed stdout early"
            messages.append(json.loads(line))  # every stdout line must be JSON
    finally:
        out, err = proc.communicate(timeout=60)
    assert out.strip() == b""  # nothing else written to stdout on shutdown
    assert [m.get("id") for m in messages] == ["1", 2, "abc"]
    assert "Stdio mode" in err.decode("utf-8", "replace")
