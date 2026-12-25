"""A second server process for the tests.

Every server process of one install works in the same data folder, so the tests of that
use the store from a child process. Children are started with ``spawn``: they share
nothing with the test but the environment and one pipe. A child never outlives its test.
"""
from __future__ import annotations

import contextlib
import multiprocessing

WAIT = 30.0     # the longest a test waits for a child's word; never slept in full

_SPAWN = multiprocessing.get_context("spawn")


class Child:
    def __init__(self, target, args) -> None:
        self._conn, theirs = _SPAWN.Pipe()
        self._proc = _SPAWN.Process(target=target, args=(theirs, *args), daemon=True)
        self._proc.start()
        theirs.close()

    def tell(self, word: str = "go") -> None:
        self._conn.send(word)

    def told(self):
        """The child's next word; the test fails when none comes in time."""
        assert self._conn.poll(WAIT), "the child process said nothing in time"
        return self._conn.recv()

    def silent_for(self, seconds: float) -> bool:
        """Whether the child says nothing for ``seconds``; a word it does say stays unread."""
        return not self._conn.poll(seconds)

    def kill(self) -> None:
        if self._proc.is_alive():
            self._proc.kill()
        self._proc.join(WAIT)
        assert not self._proc.is_alive()


@contextlib.contextmanager
def child(target, *args):
    """Run ``target(conn, *args)`` in a child process for the length of the block."""
    proc = Child(target, args)
    try:
        yield proc
    finally:
        proc.kill()
        proc._conn.close()


# -- what a child runs ------------------------------------------------------

def hold_the_lock(conn, root: str) -> None:
    """Take the store's lock, say ``held``, and keep it until killed."""
    from documents import Store
    with Store(root).locked():
        conn.send("held")
        conn.recv()


def add_versions(conn, root: str, doc_id: str, texts: list[bytes]) -> None:
    """Say ``ready``, wait for the test's word, store each text as its own version, and say
    the numbers they got."""
    from documents import Store
    store = Store(root)
    conn.send("ready")
    conn.recv()
    conn.send([store.add_version(doc_id, text) for text in texts])


def check_intake(conn, data: bytes) -> None:
    """Run ``intake.check`` and say ``(refusal or None, extra peak memory in bytes, seconds)``.

    The peak is the kernel's (libxml2 allocates outside Python), counted from the memory in
    use before the call with every library already loaded."""
    import time

    import docx  # noqa: F401 - loaded before the baseline is taken
    import intake
    import refusal

    before = _memory("VmRSS")
    with open("/proc/self/clear_refs", "w") as fh:
        fh.write("5")                            # start the peak again from here
    start, reason = time.perf_counter(), None
    try:
        intake.check(data)
    except refusal.Refused as exc:
        reason = exc.reason
    conn.send((reason, _memory("VmHWM") - before, time.perf_counter() - start))


def _memory(field: str) -> int:
    with open("/proc/self/status", encoding="ascii") as fh:
        line = next(line for line in fh if line.startswith(field + ":"))
    return int(line.split()[1]) * 1024
