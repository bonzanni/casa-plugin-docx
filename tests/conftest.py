import os
import sys

_SERVER = os.path.join(os.path.dirname(__file__), "..", "server")
# `server/` for the plugin's own modules; `server/vendor/` for its vendored dependencies
# (mcp, python-docx, lxml); `tests/` for the fixtures and the numbering corpus.
sys.path.insert(0, _SERVER)
sys.path.insert(1, os.path.join(_SERVER, "vendor"))
sys.path.insert(2, os.path.dirname(__file__))

import pytest


def pytest_configure(config):
    config.addinivalue_line("markers", "word: needs Microsoft Word on the development machine (skipped elsewhere)")


@pytest.fixture(autouse=True)
def _restore_handoff_env(monkeypatch):
    # A test that points CASA_HANDOFF_DIR at a temp root must not leak it to the next test.
    monkeypatch.delenv("CASA_HANDOFF_DIR", raising=False)


@pytest.fixture
def casa_dirs(tmp_path, monkeypatch):
    """Temp outbox and handoff roots, with Casa's two env vars pointing at them."""
    import types
    outbox, handoff = tmp_path / "outbox", tmp_path / "handoff"
    outbox.mkdir()
    handoff.mkdir()
    monkeypatch.setenv("CASA_PLUGIN_OUTBOX_DIR", str(outbox))
    monkeypatch.setenv("CASA_HANDOFF_DIR", str(handoff))
    return types.SimpleNamespace(outbox=str(outbox), handoff=str(handoff))
