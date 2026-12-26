"""The document store: every Word file the plugin works on, as whole-file versions.

Layout::

    <root>/documents/<id>/meta.json     filename, live versions, highest number, creation time
    <root>/documents/<id>/v0.docx       the original, as captured from the handoff folder or made new
    <root>/documents/<id>/v1.docx ...   one file per change
    <root>/documents.lock               the lock every use of the store takes; never deleted

Version numbers only go up: ``undo`` drops the current version and the next
``add_version`` takes highest-ever + 1, so a number always means the same bytes.
Nothing here ever rewrites an existing version file.

Several server processes of one install share this folder. One lock covers the whole
store, not one per document: a lock file inside a document's folder would be deleted by
the purge and the erase while another process holds or waits on it. Every public method
of :class:`Store` takes the lock itself; a caller that needs several of them to see one
state wraps them in :meth:`Store.locked`.
"""
from __future__ import annotations

import contextlib
import fcntl
import functools
import json
import os
import re
import secrets
import shutil
import threading
import time
from dataclasses import dataclass

import casa_handoff
import intake
from refusal import Refused

RETENTION_S = 7 * 24 * 3600
MAX_BYTES = 25_000_000

LOCK_NAME = "documents.lock"

_ID_RE = re.compile(r"^[0-9a-f]{16}$")
_STAGING = ".staging-"
_BROKEN = (OSError, ValueError, KeyError, IndexError, TypeError, OverflowError)   # what a damaged meta.json raises

_table_guard = threading.Lock()
_thread_locks: dict[str, threading.RLock] = {}   # lock path -> the lock between this process's threads
_held: dict[str, list[int]] = {}                 # lock path -> [descriptor, depth], while held


@contextlib.contextmanager
def _file_lock(path: str):
    """Hold the lock file ``path`` (created ``0600``) against every other thread and process.

    Two locks, always taken in this order: this process's ``RLock`` for the path, then an
    exclusive ``flock`` on the file. The ``flock`` is taken once, on one descriptor that
    stays open while the depth count is above zero: a second descriptor on the same file
    would wait for the first, in the same process too. So re-entry belongs to the thread
    that holds the lock, and the kernel frees the ``flock`` when its process dies."""
    with _table_guard:
        thread_lock = _thread_locks.setdefault(path, threading.RLock())
    with thread_lock:
        held = _held.get(path)
        if held is None:
            fd = os.open(path, os.O_RDWR | os.O_CREAT, 0o600)
            try:
                fcntl.flock(fd, fcntl.LOCK_EX)
            except BaseException:
                os.close(fd)
                raise
            held = _held[path] = [fd, 0]
        held[1] += 1
        try:
            yield
        finally:
            held[1] -= 1
            if not held[1]:
                del _held[path]
                os.close(held[0])   # closing the only descriptor releases the flock


def _under_lock(method):
    """Run a :class:`Store` method inside the store's lock."""
    @functools.wraps(method)
    def wrapper(self, *args, **kwargs):
        with self.locked():
            return method(self, *args, **kwargs)
    return wrapper


@dataclass
class Doc:
    id: str
    filename: str
    version: int


def docx_name(name: str | None) -> str:
    """``name`` as a file name the handoff folder may hold, ending in ``.docx``."""
    name = casa_handoff.clean_filename(name, "document.docx")
    if name.lower().endswith(".docx"):
        return name
    return casa_handoff.clean_filename(name.rstrip(". ") + ".docx", "document.docx")


def _utc(seconds: float) -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(seconds))


def _record(folder: str) -> dict:
    """The record of the document in ``folder``, read as it is and checked for the whole shape this
    plugin writes: a name, a creation time, and a history that starts at version 0, only goes up
    and ends at or below the highest number ever given. Anything else raises one of
    :data:`_BROKEN`: the purge and the listing then leave the document alone, so that a damaged
    record is never read as an old date or an empty history. The values are believed: a record of
    the right shape with a wrong date cannot be told from a true one."""
    with open(os.path.join(folder, "meta.json"), encoding="utf-8") as fh:
        meta = json.load(fh)
    created, highest, numbers = meta["created"], meta["highest"], [v["n"] for v in meta["versions"]]
    if (type(created) not in (int, float) or not isinstance(meta["filename"], str)
            or any(type(n) is not int for n in [highest, *numbers])
            or numbers[:1] != [0] or numbers != sorted(set(numbers)) or highest < numbers[-1]):
        raise ValueError("not a record of this plugin")
    return meta


def _write_atomic(path: str, data: bytes) -> None:
    """Write ``path`` through a temp file and ``os.replace``; on any failure the temp file
    goes too, so a failed write leaves no copy outside the recorded history."""
    tmp = path + ".tmp"
    try:
        with open(tmp, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, path)
    except BaseException:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


class Store:
    def __init__(self, root: str) -> None:
        self.root = root
        self._docs = os.path.join(root, "documents")
        os.makedirs(self._docs, exist_ok=True)
        self._lock_path = os.path.join(os.path.realpath(root), LOCK_NAME)   # beside documents/, not in it

    # -- internal -----------------------------------------------------------

    def _dir(self, doc_id: str) -> str:
        if not isinstance(doc_id, str) or not _ID_RE.match(doc_id):
            raise Refused(f"There is no open document with id {doc_id!r}.")
        path = os.path.join(self._docs, doc_id)
        if not os.path.isfile(os.path.join(path, "meta.json")):
            raise Refused(f"There is no open document with id {doc_id!r}; it may have expired "
                          "after 7 days or been erased. Open the file again.")
        return path

    def _meta(self, doc_id: str) -> tuple[str, dict]:
        """The document's folder and recorded state. Every read of a document's state goes
        through here, so a crash's leftovers are gone before any tool uses the document."""
        path = self._dir(doc_id)
        with open(os.path.join(path, "meta.json"), encoding="utf-8") as fh:
            meta = json.load(fh)
        self._reconcile(path, meta)
        return path, meta

    @staticmethod
    def _reconcile(path: str, meta: dict) -> None:
        """Remove every file the history does not record: a version written but never recorded
        (a crash between the version's write and the metadata's), a version an interrupted
        undo dropped, and temp files. Version numbers come from ``meta['highest']``, so a
        removed number is never handed out again once recorded."""
        keep = {"meta.json"} | {f"v{v['n']}.docx" for v in meta["versions"]}
        for name in os.listdir(path):
            if name not in keep:
                os.remove(os.path.join(path, name))

    @staticmethod
    def _save_meta(path: str, meta: dict) -> None:
        _write_atomic(os.path.join(path, "meta.json"), json.dumps(meta).encode("utf-8"))

    @staticmethod
    def _read(path: str, n: int) -> bytes:
        with open(os.path.join(path, f"v{n}.docx"), "rb") as fh:
            return fh.read()

    # -- public -------------------------------------------------------------

    def locked(self):
        """A context manager holding the store's one lock. Re-entrant for the thread that
        holds it; every other thread and server process waits."""
        return _file_lock(self._lock_path)

    @_under_lock
    def open(self, handoff_path: str) -> Doc:
        self.purge_old()
        try:
            name, data = casa_handoff.capture(handoff_path)
        except casa_handoff.HandoffError as exc:
            if exc.kind == "file_too_large":
                raise Refused(f"The file is larger than {MAX_BYTES:,} bytes, the most this plugin takes.") from None
            raise Refused(f"That path is not a file in the handoff folder ({exc}).") from None
        if len(data) > MAX_BYTES:
            raise Refused(f"The file is larger than {MAX_BYTES:,} bytes, the most this plugin takes.")
        intake.check(data)
        return self._add(casa_handoff.clean_filename(name, "document.docx"), data)

    @_under_lock
    def create(self, filename: str, data: bytes) -> Doc:
        """A new document whose version 0 is ``data``, which the caller has checked."""
        self.purge_old()
        return self._add(docx_name(filename), data)

    def _add(self, filename: str, data: bytes) -> Doc:
        doc_id = secrets.token_hex(8)
        staging = os.path.join(self._docs, _STAGING + doc_id)
        os.mkdir(staging)
        try:
            _write_atomic(os.path.join(staging, "v0.docx"), data)
            self._save_meta(staging, {
                "filename": filename,
                "created": time.time(),
                "highest": 0,
                "versions": [{"n": 0}],
            })
            os.rename(staging, os.path.join(self._docs, doc_id))
        except BaseException:
            shutil.rmtree(staging, ignore_errors=True)
            raise
        return self.get(doc_id)

    @_under_lock
    def get(self, doc_id: str) -> Doc:
        _, meta = self._meta(doc_id)
        return Doc(id=doc_id, filename=meta["filename"], version=meta["versions"][-1]["n"])

    @_under_lock
    def add_version(self, doc_id: str, data: bytes) -> int:
        path, meta = self._meta(doc_id)
        n = meta["highest"] + 1
        version = os.path.join(path, f"v{n}.docx")
        _write_atomic(version, data)
        meta["highest"] = n
        meta["versions"].append({"n": n})
        try:
            self._save_meta(path, meta)
        except BaseException:   # no version file outside the history
            try:
                os.remove(version)
            except OSError:
                pass
            raise
        return n

    @_under_lock
    def undo(self, doc_id: str) -> int:
        path, meta = self._meta(doc_id)
        if len(meta["versions"]) < 2:
            raise Refused("There is nothing to undo: the document is at its original version.")
        dropped = meta["versions"].pop()
        self._save_meta(path, meta)
        try:
            os.remove(os.path.join(path, f"v{dropped['n']}.docx"))
        except OSError:
            pass
        return meta["versions"][-1]["n"]

    @_under_lock
    def latest_bytes(self, doc_id: str) -> bytes:
        path, meta = self._meta(doc_id)
        return self._read(path, meta["versions"][-1]["n"])

    @_under_lock
    def version_bytes(self, doc_id: str, n: int) -> bytes:
        """The bytes of version ``n``, which must be in the history."""
        path, meta = self._meta(doc_id)
        if not any(v["n"] == n for v in meta["versions"]):
            raise Refused(f"Version {n} of this document no longer exists; read the current "
                          "version and ask again.")
        return self._read(path, n)

    @_under_lock
    def purge_old(self, now: float | None = None) -> int:
        """Remove documents created more than :data:`RETENTION_S` ago; returns how
        many. Abandoned staging directories of the same age go too."""
        now = time.time() if now is None else now
        removed = 0
        for entry in os.scandir(self._docs):
            try:
                if entry.name.startswith(_STAGING):
                    if now - entry.stat(follow_symlinks=False).st_mtime > RETENTION_S:
                        shutil.rmtree(entry.path, ignore_errors=True)
                    continue
                expired = now - _record(entry.path)["created"] > RETENTION_S
            except _BROKEN:
                continue
            if expired:
                shutil.rmtree(entry.path, ignore_errors=True)
                removed += 1
        return removed

    @_under_lock
    def list_documents(self, now: float | None = None) -> tuple[list[dict], int]:
        """What is stored once the expired documents are gone, newest first, and how many other
        entries the folder holds that cannot be read as a document; the erase removes those too.
        Staging directories count among them: a call that makes one holds the lock until it is
        gone, so one seen here was left by a crash.

        An entry has no id. Every agent that has the plugin shares this store, and an id is all
        one needs to read or change a document: the listing says what exists, it gives no access.

        It reads each record as it is and repairs nothing: the reconciling read the other methods
        use would delete the files of a document whose record is damaged, and a listing must not.
        A document with a recorded version whose file is gone (an erase that was interrupted) is
        counted with the unreadable, not shown as if it could still be read."""
        self.purge_old(now)
        found, unreadable = [], 0
        for name in os.listdir(self._docs):
            folder = os.path.join(self._docs, name)
            try:
                if not _ID_RE.match(name):
                    raise ValueError(name)
                meta = _record(folder)
                created, versions = meta["created"], meta["versions"]
                if not all(os.path.isfile(os.path.join(folder, f"v{v['n']}.docx")) for v in versions):
                    raise ValueError("a version file is gone")
                found.append((-created, meta["filename"], {
                    "filename": meta["filename"], "created": _utc(created), "expires": _utc(created + RETENTION_S),
                    "version": versions[-1]["n"], "versions": len(versions)}))
            except _BROKEN:
                unreadable += 1
        return [entry for *_, entry in sorted(found, key=lambda f: f[:2])], unreadable

    @_under_lock
    def erase_documents(self) -> tuple[int, list[str]]:
        """Remove everything under ``<root>/documents/`` now, staging directories and
        stray files included. Returns how many documents were removed and the sorted
        names of the entries still there afterwards (empty when the erase is complete).
        The lock file is beside that folder: the erase holds it and leaves it."""
        removed = 0
        for entry in os.scandir(self._docs):
            is_dir = entry.is_dir(follow_symlinks=False)
            try:
                if is_dir:
                    shutil.rmtree(entry.path)
                else:
                    os.unlink(entry.path)
            except OSError:
                continue   # reported by what is still there below
            if is_dir and _ID_RE.match(entry.name):
                removed += 1
        return removed, sorted(os.listdir(self._docs))
