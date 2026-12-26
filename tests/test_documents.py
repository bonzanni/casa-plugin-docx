import fcntl
import os
import stat
import threading
import time

import pytest

import casa_handoff
import documents
from documents import RETENTION_S, Store
from fixtures import in_handoff, rezip, simple_docx
from processes import WAIT, add_versions, child, hold_the_lock
from refusal import Refused


@pytest.fixture
def store(tmp_path):
    return Store(str(tmp_path / "data"))


def test_open_copies_and_never_touches_the_source(store, tmp_path):
    path = in_handoff(tmp_path, "form.docx", simple_docx()); before = open(path, "rb").read()
    doc = store.open(path)
    assert (doc.version, doc.filename) == (0, "form.docx")
    assert open(path, "rb").read() == before and store.latest_bytes(doc.id) == before

def test_versions_and_undo(store, tmp_path):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    assert store.add_version(doc.id, b"version-1") == 1 and store.add_version(doc.id, b"version-2") == 2
    assert store.undo(doc.id) == 1 and store.latest_bytes(doc.id) == b"version-1"
    assert store.add_version(doc.id, b"version-3") == 3          # a number is never reused for different content
    assert store.undo(doc.id) == 1 and store.undo(doc.id) == 0
    with pytest.raises(Refused): store.undo(doc.id)
    assert store.add_version(doc.id, b"version-4") == 4 and store.get(doc.id).version == 4

@pytest.mark.parametrize("make, word", [
    (lambda t: in_handoff(t, "a.docx", b"%PDF-1.7"), "PDF"),
    (lambda t: in_handoff(t, "a.docx", b"not a document"), "not a Word file"),
    (lambda t: in_handoff(t, "a.docx", rezip(simple_docx(), {"x.xml": b"<!DOCTYPE a><a/>"})), "DOCTYPE"),
    (lambda t: str(t / "elsewhere.docx"), "handoff"),
])
def test_refusals_store_nothing(store, tmp_path, make, word):
    with pytest.raises(Refused) as e: store.open(make(tmp_path))
    assert word in e.value.reason and not os.listdir(store.root + "/documents")

def test_a_file_over_the_size_limit_stores_nothing(store, tmp_path, monkeypatch):
    path = in_handoff(tmp_path, "a.docx", simple_docx())
    monkeypatch.setattr(documents, "MAX_BYTES", 100)
    with pytest.raises(Refused) as e: store.open(path)
    assert "100 bytes" in e.value.reason and not os.listdir(store.root + "/documents")

def test_a_file_over_the_handoff_limit_is_refused_for_its_size(store, tmp_path):
    path = in_handoff(tmp_path, "a.docx", b"x")
    with open(path, "wb") as fh: fh.truncate(25_000_001)
    with pytest.raises(Refused) as e: store.open(path)
    assert e.value.reason.startswith("The file is larger than 25,000,000 bytes")

def test_create_stores_the_bytes_as_version_0(store):
    doc = store.create("agreement", b"first")
    assert (doc.version, doc.filename) == (0, "agreement.docx") and store.get(doc.id) == doc
    assert store.latest_bytes(doc.id) == store.version_bytes(doc.id, 0) == b"first"
    assert store.add_version(doc.id, b"second") == 1 and store.undo(doc.id) == 0
    with pytest.raises(Refused): store.undo(doc.id)

@pytest.mark.parametrize("given, name", [
    ("agreement.docx", "agreement.docx"), ("Agreement.DOCX", "Agreement.DOCX"), ("report.v2", "report.v2.docx"),
    ("a/b", "a_b.docx"), ("agreement.", "agreement.docx"), ("", "document.docx"), (None, "document.docx"),
])
def test_create_cleans_the_name(store, given, name):
    assert store.create(given, b"x").filename == name

def test_create_keeps_the_extension_of_a_long_name(store):
    name = store.create("x" * 300, b"x").filename
    assert name.endswith(".docx") and casa_handoff.valid_filename(name)

def test_create_purges_what_is_old(store, monkeypatch):
    old = store.create("old", b"x")
    now = time.time()
    monkeypatch.setattr(time, "time", lambda: now + RETENTION_S + 60)
    new = store.create("new", b"x")
    assert os.listdir(store.root + "/documents") == [new.id] and old.id != new.id

def test_a_version_that_is_gone_is_refused(store):
    doc = store.create("a", b"0"); store.add_version(doc.id, b"1"); store.undo(doc.id)
    with pytest.raises(Refused) as e: store.version_bytes(doc.id, 1)
    assert "Version 1" in e.value.reason

@pytest.mark.parametrize("doc_id", ["0" * 16, "../../etc", "", None])
def test_an_unknown_document_is_refused(store, doc_id):
    with pytest.raises(Refused): store.get(doc_id)

def test_purge_removes_only_old(store, tmp_path):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    assert store.purge_old(now=time.time() + RETENTION_S - 60) == 0
    assert store.purge_old(now=time.time() + RETENTION_S + 60) == 1

def test_erase_documents_removes_everything_and_reports_what_is_left(store, tmp_path, monkeypatch):
    import shutil
    keep, gone = store.open(in_handoff(tmp_path, "form.docx", simple_docx())), store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    docs = tmp_path / "data" / "documents"
    (docs / ".staging-abc").mkdir(); (docs / "stray.tmp").write_bytes(b"x")
    real = shutil.rmtree

    def stuck(path, *a, **k):
        if keep.id in str(path):
            raise PermissionError(13, "Permission denied", str(path))
        return real(path, *a, **k)

    monkeypatch.setattr(shutil, "rmtree", stuck)
    removed, left = store.erase_documents()
    assert removed == 1 and left == [keep.id] and sorted(os.listdir(docs)) == [keep.id]
    monkeypatch.setattr(shutil, "rmtree", real)
    assert store.erase_documents() == (1, []) and os.listdir(docs) == []


def test_a_failed_metadata_save_leaves_no_version_file(store, tmp_path, monkeypatch):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    folder = os.path.join(str(tmp_path / "data"), "documents", doc.id)
    before = sorted(os.listdir(folder))
    real = type(store)._save_meta

    def broken(path, meta):
        raise OSError(28, "No space left on device")

    monkeypatch.setattr(type(store), "_save_meta", staticmethod(broken))
    with pytest.raises(OSError):
        store.add_version(doc.id, b"version-signed")
    assert sorted(os.listdir(folder)) == before
    monkeypatch.setattr(type(store), "_save_meta", staticmethod(real))
    assert store.add_version(doc.id, b"version-next") == 1 and store.latest_bytes(doc.id) == b"version-next"


@pytest.mark.parametrize("call", ["replace", "fsync"])
def test_a_failed_version_write_leaves_the_folder_as_it_was(store, tmp_path, monkeypatch, call):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    store.add_version(doc.id, b"version-1")
    folder = os.path.join(str(tmp_path / "data"), "documents", doc.id)
    before = {n: open(os.path.join(folder, n), "rb").read() for n in os.listdir(folder)}

    def broken(*a, **k):
        raise OSError(5, "Input/output error")

    monkeypatch.setattr(os, call, broken)
    with pytest.raises(OSError):
        store.add_version(doc.id, b"version-signed")
    with pytest.raises(OSError):
        store.undo(doc.id)
    monkeypatch.undo()
    assert {n: open(os.path.join(folder, n), "rb").read() for n in os.listdir(folder)} == before


def test_files_a_crash_left_outside_the_history_are_removed_on_load(store, tmp_path):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    folder = os.path.join(str(tmp_path / "data"), "documents", doc.id)
    for name in ("v1.docx", "v2.docx.tmp", "meta.json.tmp"):    # a crash between a write and its record
        with open(os.path.join(folder, name), "wb") as fh:
            fh.write(b"version-signed")
    assert store.get(doc.id).version == 0
    assert sorted(os.listdir(folder)) == ["meta.json", "v0.docx"]
    assert store.add_version(doc.id, b"version-next") == 1 and store.latest_bytes(doc.id) == b"version-next"
    store.add_version(doc.id, b"version-2"); store.undo(doc.id)
    with open(os.path.join(folder, "v2.docx"), "wb") as fh:  # an undo that crashed before removing its file
        fh.write(b"version-2")
    assert store.get(doc.id).version == 1 and sorted(os.listdir(folder)) == ["meta.json", "v0.docx", "v1.docx"]
    assert store.add_version(doc.id, b"version-3") == 3          # highest-ever + 1: 2 is never reused


def test_an_entry_that_cannot_be_removed_on_load_is_an_error(store, tmp_path, monkeypatch):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    folder = os.path.join(str(tmp_path / "data"), "documents", doc.id)
    open(os.path.join(folder, "v1.docx"), "wb").close()

    def stuck(path, *a, **k):
        raise PermissionError(13, "Permission denied", str(path))

    monkeypatch.setattr(os, "remove", stuck)
    with pytest.raises(PermissionError):
        store.get(doc.id)


def _descriptors_on(path: str) -> int:
    """How many of this process's open descriptors are on ``path``."""
    count = 0
    for fd in os.listdir("/proc/self/fd"):
        try:
            count += os.readlink(f"/proc/self/fd/{fd}") == path
        except OSError:      # the descriptor that listed the folder is gone by now
            pass
    return count


def test_the_lock_is_one_private_file_beside_the_documents_folder(store, tmp_path):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    lock = os.path.realpath(os.path.join(store.root, "documents.lock"))
    assert sorted(os.listdir(store.root)) == ["documents", "documents.lock"]
    assert stat.S_IMODE(os.stat(lock).st_mode) == 0o600
    with store.locked():
        with store.locked():                             # the holder's own re-entry does not block
            assert store.add_version(doc.id, b"version-1") == 1
        assert _descriptors_on(lock) == 1                # and leaving it does not let go
    assert _descriptors_on(lock) == 0
    assert store.purge_old(now=time.time() + RETENTION_S + 60) == 1
    assert store.erase_documents() == (0, []) and os.path.isfile(lock)


def test_a_second_thread_of_one_process_waits_for_the_lock(store):
    order = []

    def second():
        with Store(store.root).locked():
            order.append("second")

    thread = threading.Thread(target=second, daemon=True)
    with store.locked():
        thread.start()
        thread.join(0.3)
        assert thread.is_alive() and order == []
        order.append("first")
    thread.join(WAIT)
    assert order == ["first", "second"]


def test_every_use_of_the_store_waits_for_the_lock(store, tmp_path):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    another = in_handoff(tmp_path, "another.docx", simple_docx())
    uses = {
        "open": lambda: store.open(another),
        "get": lambda: store.get(doc.id),
        "add_version": lambda: store.add_version(doc.id, b"version-1"),
        "undo": lambda: store.undo(doc.id),
        "latest_bytes": lambda: store.latest_bytes(doc.id),
        "create": lambda: store.create("new", b"x"),
        "version_bytes": lambda: store.version_bytes(doc.id, 0),
        "purge_old": store.purge_old,
        "erase_documents": store.erase_documents,
    }
    returned = []

    def use(name):
        try:
            uses[name]()
        except Refused:      # the order is free once the lock is: the erase or the undo may come first
            pass
        returned.append(name)

    threads = [threading.Thread(target=use, args=(name,), daemon=True) for name in uses]
    with child(hold_the_lock, store.root) as holder:
        assert holder.told() == "held"
        for thread in threads:
            thread.start()
        threads[-1].join(0.3)
        assert returned == []
        holder.kill()
        for thread in threads:
            thread.join(WAIT)
    assert sorted(returned) == sorted(uses)


def test_a_dead_holder_frees_the_lock(store, tmp_path):
    doc = store.open(in_handoff(tmp_path, "form.docx", simple_docx()))
    got = []
    with child(hold_the_lock, store.root) as holder:
        assert holder.told() == "held"
        probe = os.open(os.path.join(store.root, "documents.lock"), os.O_RDWR)
        try:
            with pytest.raises(BlockingIOError):         # the child does hold it
                fcntl.flock(probe, fcntl.LOCK_EX | fcntl.LOCK_NB)
        finally:
            os.close(probe)
        holder.kill()
        writer = threading.Thread(target=lambda: got.append(store.add_version(doc.id, b"version-1")), daemon=True)
        writer.start()
        writer.join(WAIT)
    assert got == [1]


def test_two_processes_writing_at_once_lose_no_version(store):
    doc = store.create("a", b"0")
    texts = [[f"{who}-{i}".encode() for i in range(20)] for who in "ab"]
    with child(add_versions, store.root, doc.id, texts[0]) as a, child(add_versions, store.root, doc.id, texts[1]) as b:
        assert a.told() == b.told() == "ready"
        a.tell(); b.tell()
        numbers = [a.told(), b.told()]
    assert sorted(numbers[0] + numbers[1]) == list(range(1, 41))
    for mine, got in zip(texts, numbers):
        assert [store.version_bytes(doc.id, n) for n in got] == mine
    assert store.get(doc.id).version == 40
