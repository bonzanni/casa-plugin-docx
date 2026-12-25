"""Passing a Word file on through the handoff folder, and showing it in the
operator's chat.

`export` publishes the file to the handoff folder, so other plugins can take it
by path. Casa sends only files staged in its plugin outbox, deposited with its
broker as an `operator_file`; Casa posts the file after the tool returns.
`send_to_chat` publishes the file to the handoff folder, stages the same bytes
in the outbox and deposits them, in that order. The deposit is last because it
cannot be taken back: once it succeeds Casa will send the file. A failure at
staging or deposit removes the staged file and the published handoff file, so a
failed call leaves nothing behind.
"""
from __future__ import annotations

import contextlib
import os
import secrets
import tempfile

import casa_broker
import casa_handoff
from documents import docx_name

FILE_SLOT = "file"
PRODUCER = "docx"
OUTBOX_ENV = "CASA_PLUGIN_OUTBOX_DIR"
DEFAULT_OUTBOX = "/data/plugin-outbox"
CHAT_MAX_BYTES = 20 * 1024 * 1024
_deposit_file = casa_broker.deposit_file     # test seam


class DeliveryFailed(Exception):
    """Nothing was exported or sent. `reason` is a sentence for the assistant to relay."""

    def __init__(self, reason: str):
        super().__init__(reason)
        self.reason = reason


def _stage_in_outbox(data: bytes, ext: str) -> str:
    """Write ``data`` into Casa's plugin outbox under a fresh name and return
    the path. Written as a ``.part`` file and renamed, so Casa never claims a
    half-written file."""
    outbox = os.environ.get(OUTBOX_ENV) or DEFAULT_OUTBOX
    refusal = "Casa's plugin outbox {} cannot be written ({}); nothing was sent."
    try:
        fd, tmp = tempfile.mkstemp(dir=outbox, prefix=f".{PRODUCER}-", suffix=".part")
    except OSError as exc:
        raise DeliveryFailed(refusal.format(outbox, exc.strerror)) from None
    path = os.path.join(outbox, f"{PRODUCER}-{secrets.token_hex(8)}{ext}")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.rename(tmp, path)
    except OSError as exc:
        with contextlib.suppress(OSError):
            os.unlink(tmp)
        raise DeliveryFailed(refusal.format(outbox, exc.strerror)) from None
    return path


def _remove_published(path: str) -> None:
    """Remove a published handoff file and its now-empty directory."""
    with contextlib.suppress(OSError):
        os.unlink(path)
    with contextlib.suppress(OSError):
        os.rmdir(os.path.dirname(path))


def _deposit(path: str, *, kind: str, caption: str, filename: str,
             published: str) -> str:
    """Deposit the staged file; on a refusal remove it and the ``published`` handoff file."""
    try:
        return _deposit_file(FILE_SLOT, path, kind=kind, caption=caption, filename=filename)
    except casa_broker.DepositFailed as exc:
        with contextlib.suppress(OSError):
            os.unlink(path)
        _remove_published(published)
        raise DeliveryFailed(
            f"Casa did not accept the file for the chat ({exc.code}); nothing was sent."
            + (" The caption must be one short line." if exc.code == "bad_caption" else "")
        ) from None


def _publish(data: bytes, filename: str, nothing: str) -> dict:
    """Publish ``data`` to the handoff folder under its cleaned name; ``nothing`` ends the refusal."""
    try:
        return casa_handoff.publish(PRODUCER, docx_name(filename), data=data)
    except casa_handoff.HandoffError as exc:
        raise DeliveryFailed(f"The handoff folder refused the file ({exc}); {nothing}.") from None


def export(data: bytes, filename: str) -> dict:
    """Publish ``data`` to the handoff folder. Returns its path, name and size."""
    if len(data) > casa_handoff.MAX_FILE_BYTES:
        raise DeliveryFailed(
            f"The file is larger than {casa_handoff.MAX_FILE_BYTES:,} bytes, the most the "
            "handoff folder takes; nothing was exported.")
    out = _publish(data, filename, "nothing was exported")
    return {"handoff_path": out["path"], "filename": out["filename"], "size_bytes": out["size_bytes"]}


def send_to_chat(data: bytes, filename: str, caption: str = "") -> dict:
    """Publish ``data`` to the handoff folder, stage it in the outbox and deposit
    it as an Office file. Returns the chat reference, the handoff path and the
    name the operator sees."""
    if len(data) > CHAT_MAX_BYTES:
        raise DeliveryFailed(
            f"The file is larger than {CHAT_MAX_BYTES // (1024 * 1024)} MB, the most Casa "
            "can send to the chat; nothing was sent.")
    out = _publish(data, filename, "nothing was sent")
    try:
        staged = _stage_in_outbox(data, ".docx")
    except DeliveryFailed:
        _remove_published(out["path"])
        raise
    reference = _deposit(staged, kind="office", caption=caption, filename=out["filename"],
                         published=out["path"])
    return {"file": reference, "handoff_path": out["path"], "sent_as": out["filename"]}
