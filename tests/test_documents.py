import fcntl
import os
import re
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


def _at(monkeypatch, seconds):
    monkeypatch.setattr(time, "time", lambda: seconds)

def test_the_listing_of_an_empty_store_is_empty(store):
    assert store.list_documents() == ([], 0)

def test_the_listing_shows_the_newest_first_with_its_versions(store, monkeypatch):
    _at(monkeypatch, 1_000_000_000.9)
    edited = store.create("edited", b"0"); store.add_version(edited.id, b"1")
    _at(monkeypatch, 1_000_000_060)
    undone = store.create("undone", b"0"); store.add_version(undone.id, b"1"); store.undo(undone.id)
    later = store.create("later", b"0"); store.add_version(later.id, b"1"); store.undo(later.id)
    store.add_version(later.id, b"2")
    listed, unreadable = store.list_documents()
    assert unreadable == 0 and listed == [            # equal times: by name
        {"filename": "later.docx", "created": "2001-09-09T01:47:40Z", "expires": "2001-09-16T01:47:40Z",
         "version": 2, "versions": 2},
        {"filename": "undone.docx", "created": "2001-09-09T01:47:40Z", "expires": "2001-09-16T01:47:40Z",
         "version": 0, "versions": 1},
        {"filename": "edited.docx", "created": "2001-09-09T01:46:40Z", "expires": "2001-09-16T01:46:40Z",
         "version": 1, "versions": 2}]

def test_the_listing_orders_equal_times_by_name(store, monkeypatch):
    _at(monkeypatch, 1_000_000_000)
    for name in "hgfedcba": store.create(name, b"x")
    assert [d["filename"][0] for d in store.list_documents()[0]] == list("abcdefgh")

def test_the_listing_holds_the_lock_while_it_reads(store, monkeypatch):
    store.create("a", b"x")
    real, held = os.listdir, []
    def listdir(path):
        held.append(store._lock_path in documents._held)
        return real(path)
    monkeypatch.setattr(documents.os, "listdir", listdir)
    assert len(store.list_documents()[0]) == 1 and held == [True]

def test_the_listing_removes_what_expired(store, monkeypatch):
    _at(monkeypatch, 1_000_000_000)
    store.create("old", b"x")
    _at(monkeypatch, 1_000_000_060)
    new = store.create("new", b"x")
    listed, _ = store.list_documents(now=1_000_000_030 + RETENTION_S)
    assert [d["filename"] for d in listed] == ["new.docx"] and os.listdir(store.root + "/documents") == [new.id]

def test_the_listing_gives_no_id(store):
    # the store is shared by every agent that has the plugin, and an id is access to the document
    made = [store.create(name, b"x") for name in ("a", "b")]
    listed, _ = store.list_documents()
    assert len(listed) == 2
    for entry in listed:
        assert set(entry) == {"filename", "created", "expires", "version", "versions"}
    assert not re.search("[0-9a-f]{16}", repr(listed)) and not any(doc.id in repr(listed) for doc in made)

def test_the_listing_reads_the_record_and_repairs_nothing(store):
    doc = store.create("a", b"0")
    folder = os.path.join(store.root, "documents", doc.id)
    with open(os.path.join(folder, "v1.docx"), "wb") as fh: fh.write(b"never recorded")
    (entry,), unreadable = store.list_documents()
    assert (entry["version"], entry["versions"], unreadable) == (0, 1, 0)
    assert sorted(os.listdir(folder)) == ["meta.json", "v0.docx", "v1.docx"]   # the next use of the document tidies

def test_the_listing_is_what_the_erase_removes(store):
    for name in "abc": store.create(name, b"x")
    listed, unreadable = store.list_documents()
    assert unreadable == 0 and store.erase_documents() == (len(listed), []) and len(listed) == 3
    assert store.list_documents() == ([], 0)

@pytest.mark.parametrize("meta", [None, b"{", b"[]", b"{}", b'{"created": null}',
                                  b'{"filename": "a.docx", "created": 9e9, "highest": 0, "versions": []}',
                                  b'{"filename": 5, "created": 9e9, "highest": 0, "versions": [{"n": 0}]}',
                                  b'{"filename": "a.docx", "created": false, "highest": 0, "versions": [{"n": 0}]}',
                                  b'{"filename": "a.docx", "created": true, "highest": 0, "versions": [{"n": 0}]}',
                                  b'{"filename": "a.docx", "created": "1", "highest": 0, "versions": [{"n": 0}]}',
                                  b'{"filename": "a.docx", "created": 9e9, "highest": 0, "versions": {"n": 0}}',
                                  b'{"filename": "a.docx", "created": 9e9, "highest": 0, "versions": [{"n": "0"}]}',
                                  b'{"filename": "a.docx", "created": 9e9, "highest": 0, "versions": [{"n": true}]}',
                                  b'{"filename": "a.docx", "created": 1e300, "highest": 0, "versions": [{"n": 0}]}'])
def test_a_document_whose_record_is_broken_is_counted_and_left_as_it_is(store, meta):
    store.create("good", b"x"); bad = store.create("bad", b"x")
    path = os.path.join(store.root, "documents", bad.id, "meta.json")
    os.remove(path)
    if meta is not None:
        with open(path, "wb") as fh: fh.write(meta)
    listed, unreadable = store.list_documents()
    assert [d["filename"] for d in listed] == ["good.docx"] and unreadable == 1
    assert sorted(os.listdir(os.path.dirname(path))) == (["v0.docx"] if meta is None else ["meta.json", "v0.docx"])

@pytest.mark.parametrize("record", [
    b'{"filename": "a.docx", "created": false, "highest": 0, "versions": [{"n": 0}]}',   # false and true are numbers
    b'{"filename": "a.docx", "created": true, "highest": 0, "versions": [{"n": 0}]}',    # to Python: 1970 as a date
    b'{"filename": "a.docx", "created": null, "highest": 0, "versions": [{"n": 0}]}',
    b'{"filename": "a.docx", "created": "1", "highest": 0, "versions": [{"n": 0}]}',
    b'{"filename": "a.docx", "created": 1, "highest": 0, "versions": []}',               # old, but not a record of ours
    b'{"filename": 5, "created": 1, "highest": 0, "versions": [{"n": 0}]}',
    b'{"filename": "a.docx", "created": 1, "highest": 0, "versions": [{"n": true}]}',
    b'{"filename": "a.docx", "created": 1, "versions": [{"n": 0}]}',                     # no highest number
    b'{"filename": "a.docx", "created": 1, "highest": "0", "versions": [{"n": 0}]}',
    b'{"filename": "a.docx", "created": 1, "highest": 0, "versions": [{"n": 0}, {"n": 1}]}',   # above the highest
    b'{"filename": "a.docx", "created": 1, "highest": 1, "versions": [{"n": 0}, {"n": 0}]}',   # one number twice
    b'{"filename": "a.docx", "created": 1, "highest": 1, "versions": [{"n": 1}]}',             # no version 0
    b'{"filename": "a.docx", "created": 1, "highest": 2, "versions": [{"n": 0}, {"n": 2}, {"n": 1}]}',   # goes down
    b'{"filename": "a.docx", "created": 1, "highest": 0, "versions": {"n": 0}}',
    b'{"filename": "a.docx", "created": 1, "highest": true, "versions": [{"n": 0}]}',
    b'{"filename": "a.docx", "created": 1, "highest": 1, "versions": [{"n": 0}, {"n": true}]}'])
def test_a_broken_record_is_not_purged_as_if_it_were_old(store, record):
    doc = store.create("a", b"x")
    folder = os.path.join(store.root, "documents", doc.id)
    with open(os.path.join(folder, "meta.json"), "wb") as fh: fh.write(record)
    assert store.purge_old() == 0 and sorted(os.listdir(folder)) == ["meta.json", "v0.docx"]
    assert store.list_documents() == ([], 1) and sorted(os.listdir(folder)) == ["meta.json", "v0.docx"]

@pytest.mark.parametrize("gone", [0, 1])
def test_a_document_with_a_version_file_gone_is_counted_not_listed(store, gone):
    doc = store.create("a", b"0"); store.add_version(doc.id, b"1"); store.create("b", b"x")
    os.remove(os.path.join(store.root, "documents", doc.id, f"v{gone}.docx"))   # as an interrupted erase leaves it
    listed, unreadable = store.list_documents()
    assert [d["filename"] for d in listed] == ["b.docx"] and unreadable == 1

def test_stray_entries_are_counted_as_the_erase_removes_them(store):
    docs = os.path.join(store.root, "documents")
    doc = store.create("a", b"x")                        # a whole document under a staging name, as a crash just
    os.rename(os.path.join(docs, doc.id), os.path.join(docs, ".staging-" + doc.id))   # before the rename leaves it
    with open(os.path.join(docs, "stray.tmp"), "wb"): pass
    assert store.list_documents() == ([], 2)
    assert store.erase_documents() == (0, []) and store.list_documents() == ([], 0)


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
        "list_documents": store.list_documents,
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
