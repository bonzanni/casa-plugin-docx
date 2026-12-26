"""The manifest Casa installs from says what the server serves."""
import asyncio
import json
import os

import docx_server

ROOT = os.path.join(os.path.dirname(__file__), "..")
TOOLS = {"new_docx", "open_docx", "read_docx", "edit_docx", "undo_docx_edit", "export_docx", "send_docx_to_chat",
         "list_docx_documents", "erase_docx_documents"}


def _json(*path):
    with open(os.path.join(ROOT, *path), encoding="utf-8") as fh:
        return json.load(fh)


def _manifest():
    return _json(".claude-plugin", "plugin.json")


def _served():
    return {t.name: t for t in asyncio.run(docx_server.mcp.list_tools())}


def test_manifest_agrees_with_the_server():
    manifest = _manifest()
    casa = manifest["casa"]
    assert manifest["name"] == "docx" and manifest["license"] == "MIT"
    assert set(_served()) == TOOLS == set(casa["resultContract"]["tools"])
    assert sorted(casa["provides_tools"]) == sorted(f"mcp__plugin_docx_docx__{name}" for name in TOOLS)
    assert casa["resultContract"]["version"] == 1


def test_only_the_send_tool_delivers():
    contract = _manifest()["casa"]["resultContract"]["tools"]
    assert contract.pop("send_docx_to_chat") == {
        "result": "capability", "provides": ["file"], "delivers": {"file": "operator_file"}, "filename": True}
    assert all(entry == {"result": "safe"} for entry in contract.values())


def test_the_erase_tool_is_protected_and_in_no_profile():
    casa = _manifest()["casa"]
    assert casa["eraseTool"] == "erase_docx_documents"
    (protected,) = casa["protectedTools"]
    assert protected["name"] == casa["eraseTool"] and 0 < len(protected["summary"]) <= 200
    assert casa["profiles"] == {"read": ["open_docx", "read_docx", "export_docx", "send_docx_to_chat"]}
    assert set(casa["profiles"]["read"]) <= TOOLS


def test_every_tool_and_argument_is_described_and_nothing_undeclared_is_taken():
    for name, tool in _served().items():
        assert 0 < len(tool.description) <= 2_000, name       # Claude Code shows up to 2,048 characters
        assert tool.input_schema["additionalProperties"] is False, name
        for argument, schema in tool.input_schema["properties"].items():
            assert schema.get("description"), (name, argument)
        assert "ctx" not in tool.input_schema["properties"]


def test_mcp_json_starts_the_server():
    server = _json(".mcp.json")["mcpServers"]["docx"]
    assert server == {"command": "python3", "args": ["${CLAUDE_PLUGIN_ROOT}/server/docx_server.py"],
                      "env": {"PYTHONPATH": "${CLAUDE_PLUGIN_ROOT}/server/vendor"}}
