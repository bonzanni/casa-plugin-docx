"""The real server process, started as .mcp.json says and spoken to over stdio as Casa's Claude CLI does.

Raw newline-delimited JSON-RPC is written here on purpose: it is what the CLI sends, and it does not depend
on the vendored SDK's own client.
"""
import json
import os
import queue
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

from test_manifest import TOOLS, _json

ROOT = Path(__file__).resolve().parent.parent
CLIENT_PROTOCOL = "2025-11-25"
TIMEOUT_S = 30


def _started(data: Path, errors):
    """The server of .mcp.json; `python3` is the interpreter of this test (CPython 3.11, as in Casa)."""
    entry = _json(".mcp.json")["mcpServers"]["docx"]
    def path(value):
        return value.replace("${CLAUDE_PLUGIN_ROOT}", str(ROOT))
    assert entry["command"] == "python3"
    env = {"PATH": os.environ.get("PATH", ""), "PYTHONDONTWRITEBYTECODE": "1", "CLAUDE_PLUGIN_DATA": str(data),
           **{key: path(value) for key, value in entry["env"].items()}}
    return subprocess.Popen([sys.executable, *map(path, entry["args"])], stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=errors, text=True, env=env, cwd=str(data))


def _ask(data: Path, exchanges: list[tuple[list[dict], int]]) -> dict[int, dict]:
    """For each exchange, write its messages and read until the answer with that id arrives. The input stays
    open until the last answer is in: the SDK drops the calls still running when it ends."""
    errors = data.parent / "stderr"
    lines, answers, deadline = queue.Queue(), {}, time.monotonic() + TIMEOUT_S
    with errors.open("w") as stderr:
        server = _started(data, stderr)

    def pump():
        for line in server.stdout:
            lines.put(line)
        lines.put(None)

    reader = threading.Thread(target=pump, daemon=True)
    reader.start()
    try:
        for messages, wanted in exchanges:
            server.stdin.write("".join(json.dumps(message) + "\n" for message in messages))
            server.stdin.flush()
            while wanted not in answers:
                try:
                    line = lines.get(timeout=max(0, deadline - time.monotonic()))
                except queue.Empty:
                    pytest.fail(f"no answer {wanted} within {TIMEOUT_S}s: {errors.read_text()}")
                assert line is not None, f"the server ended before answer {wanted}: {errors.read_text()}"
                message = json.loads(line)
                if "id" in message:
                    answers[message["id"]] = message
        server.stdin.close()
        assert server.wait(timeout=TIMEOUT_S) == 0, errors.read_text()
    finally:
        if server.poll() is None:
            server.kill()
            server.wait()
        reader.join(timeout=TIMEOUT_S)
        server.stdin.close()
        server.stdout.close()
    return answers


def _call(ident: int, name: str, **arguments) -> dict:
    return {"jsonrpc": "2.0", "id": ident, "method": "tools/call", "params": {"name": name, "arguments": arguments}}


def test_the_server_starts_lists_its_tools_and_answers(tmp_path):
    data = tmp_path / "data"
    data.mkdir()
    answers = _ask(data, [
        ([{"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
            "protocolVersion": CLIENT_PROTOCOL, "capabilities": {"roots": {}},
            "clientInfo": {"name": "claude-code", "version": "2.1.293"}}}], 1),
        ([{"jsonrpc": "2.0", "method": "notifications/initialized"},
          {"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}}], 2),
        ([_call(3, "new_docx", filename="note", blocks=[{"text": "Hello"}])], 3),
        ([_call(4, "read_docx", doc_id="0" * 16)], 4),
    ])
    assert answers[1]["result"]["protocolVersion"] == CLIENT_PROTOCOL
    assert answers[1]["result"]["serverInfo"]["name"] == "docx"
    names = [tool["name"] for tool in answers[2]["result"]["tools"]]
    assert sorted(names) == sorted(TOOLS)
    made = json.loads(answers[3]["result"]["content"][0]["text"])
    assert made["filename"] == "note.docx" and made["items"] == [{"n": 1, "text": "Hello"}]
    assert "structuredContent" not in answers[3]["result"]
    assert answers[4]["result"]["isError"] is True
    assert "no open document" in answers[4]["result"]["content"][0]["text"]
