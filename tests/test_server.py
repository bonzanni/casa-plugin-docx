"""What each tool does around the store: the plain functions of docx_server, and the tools as served."""
from __future__ import annotations

import asyncio
import io
import json
import os
import re
import types

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

import casa_broker
import casa_handoff
import delivery
import docx_server
import package_check
import reading
from fixtures import files_under, in_handoff, marked_docx, parts_of, rezip, saved, simple_docx
from mcp.server.mcpserver.exceptions import ToolError
from refusal import Refused

REFERENCE = "casa-cap-" + "0" * 32
CLAUSES = ["1", "1.1", "(a)"]
AGREEMENT = [
    {"text": "Services agreement", "style": "Title"},
    {"type": "table", "borders": False, "rows": [["<b>Fennick Holding</b>", "<b>Quarrow Trading</b>"]]},
    {"text": "Services", "list": "clauses", "level": 1, "style": "Heading 1"},
    {"text": "Quarrow shall advise Fennick.", "list": "clauses", "level": 2},
    {"text": "Fees", "list": "clauses", "level": 1, "style": "Heading 1"},
    {"text": "The fee is EUR 100 per day.", "list": "clauses", "level": 2},
    {"text": "travel excluded;", "list": "clauses", "level": 3},
    {"text": "Signed by both parties."},
]


@pytest.fixture
def store(tmp_path, casa_dirs, monkeypatch):
    monkeypatch.setenv("CLAUDE_PLUGIN_DATA", str(tmp_path / "data"))
    return docx_server._store()


def agreement(store, **more):
    return docx_server.new(store, "agreement", AGREEMENT, lists={"clauses": CLAUSES}, **more)


def call(name, **arguments):
    result = asyncio.run(docx_server.mcp.call_tool(name, arguments))
    (content,) = result.content
    return json.loads(content.text)


def everything(store, doc_id):
    return docx_server.read(store, doc_id, limit=500)["items"]


def texts(items):
    return [item.get("text") for item in items]


def items_of(data):
    return reading.items(docx.Document(io.BytesIO(data)))


def base_file() -> bytes:
    """A base with a named list, a header and a footer that counts pages, and text of its own."""
    made = docx_server.build.new_document()
    lists = docx_server.build.Lists(made, {"house": ["Article 1", "1.1"]})
    docx_server.build.append(made, docx_server.build.make(made, [{"text": "Old text", "list": "house"}], lists, []))
    docx_server.headers.set_text(made, "header", "Fennick Holding")
    docx_server.headers.set_text(made, "footer", "Page <page/> of <pages/>")
    return saved(made)


# ---------------------------------------------------------------- the whole flow

def test_new_read_edit_undo_export(store):
    made = agreement(store, footer="Page <page/>", page={"size": "A4", "orientation": "portrait"})
    doc_id = made["doc_id"]
    assert made["filename"] == "agreement.docx" and made["version"] == 0
    assert made["check"] == "opens again; 8 items" and made["items_total"] == 8
    assert made["footer"] == {"other": "Page <page/>"} and made["lists"]["clauses"] == CLAUSES
    assert [i.get("number") for i in made["items"]] == [None, None, "1", "1.1", "2", "2.1", "(a)", None]

    read = docx_server.read(store, doc_id)
    assert read["items"] == made["items"] and read["version"] == 0

    edited = docx_server.edit(store, doc_id, 0, [
        {"op": "replace", "n": 6, "text": "The fee is <b>EUR 200</b> per day."}])
    assert edited["version"] == 1 and edited["doc_id"] == doc_id and edited["filename"] == "agreement.docx"
    assert edited["check"] == "opens again; 8 items" and "elements" not in edited
    after = everything(store, doc_id)
    assert after[5]["text"] == "The fee is <b>EUR 200</b> per day." and after[5]["number"] == "2.1"

    out = docx_server.export(store, doc_id, version=1)
    name, data = casa_handoff.capture(out["handoff_path"])
    assert (name, out["filename"], out["version"], out["size_bytes"]) == ("agreement.docx",) * 2 + (1, len(data))
    assert items_of(data) == after

    assert docx_server.undo(store, doc_id) == {"doc_id": doc_id, "version": 0, "items_total": 8}
    assert everything(store, doc_id) == made["items"]
    with pytest.raises(Refused, match="nothing to undo"):
        docx_server.undo(store, doc_id)


def test_a_number_is_never_given_to_other_bytes(store):
    doc_id = agreement(store)["doc_id"]
    change = [{"op": "replace", "n": 1, "text": "Another title"}]
    assert docx_server.edit(store, doc_id, 0, change)["version"] == 1
    docx_server.undo(store, doc_id)
    again = docx_server.edit(store, doc_id, 0, change)
    assert again["version"] == 2 == store.get(doc_id).version


def test_the_store_holds_the_bytes_the_result_describes(store):
    doc_id = agreement(store)["doc_id"]
    out = docx_server.edit(store, doc_id, 0, [{"op": "insert", "at": "end", "blocks": [{"text": "Annex"}]}])
    stored = items_of(store.version_bytes(doc_id, out["version"]))
    assert stored[-1]["text"] == "Annex" and out["items"] == stored[-3:]


# ---------------------------------------------------------------- open and export

def test_open_and_export_without_an_edit_keeps_every_part(store, tmp_path):
    source = marked_docx()
    opened = docx_server.open_file(store, in_handoff(tmp_path, "letter.docx", source))
    assert opened["version"] == 0 and opened["filename"] == "letter.docx" and opened["check"] == "opened; 2 items"
    assert opened["marks"] == {"comments": 1, "tracked_changes": 2, "footnotes": 0}
    _, data = casa_handoff.capture(docx_server.export(store, opened["doc_id"])["handoff_path"])
    assert parts_of(data) == parts_of(source) and data == source


def test_export_under_another_name_and_only_the_current_version(store):
    doc_id = agreement(store)["doc_id"]
    assert docx_server.export(store, doc_id, filename="final")["filename"] == "final.docx"
    with pytest.raises(Refused, match="at version 0, not 3"):
        docx_server.export(store, doc_id, version=3)


def test_a_file_whose_reading_fails_is_not_kept(store, tmp_path, monkeypatch):
    path = in_handoff(tmp_path, "odd.docx", simple_docx())
    def broken(*a, **k): raise KeyError("x")
    monkeypatch.setattr(reading, "read", broken)
    with pytest.raises(Refused, match="cannot read this file's structure"):
        docx_server.open_file(store, path)
    assert files_under(store.root + "/documents") == []


def test_open_refuses_what_is_not_a_word_file(store, tmp_path):
    with pytest.raises(Refused, match="PDF"):
        docx_server.open_file(store, in_handoff(tmp_path, "a.pdf", b"%PDF-1.7"))
    with pytest.raises(Refused, match="handoff"):
        docx_server.open_file(store, "/etc/hostname")
    assert files_under(store.root + "/documents") == []


def test_read_pages_and_finds(store):
    doc_id = agreement(store)["doc_id"]
    page = docx_server.read(store, doc_id, start=3, limit=2)
    assert [i["n"] for i in page["items"]] == [3, 4] and page["next_start"] == 5 and "styles" not in page
    assert [i["n"] for i in docx_server.read(store, doc_id, contains="EUR 100")["items"]] == [6]


# ---------------------------------------------------------------- nothing stored on a refusal

def test_a_stale_version_is_refused(store):
    doc_id = agreement(store)["doc_id"]
    change = [{"op": "replace", "n": 1, "text": "New title"}]
    docx_server.edit(store, doc_id, 0, change)
    with pytest.raises(Refused) as caught:
        docx_server.edit(store, doc_id, 0, [{"op": "delete", "n": 1}])
    assert caught.value.reason == ("The document is at version 1, not 0: read it again (read_docx) and base the "
                                   "edits on what it shows.")
    assert store.get(doc_id).version == 1 and everything(store, doc_id)[0]["text"] == "New title"


@pytest.mark.parametrize("edits", [
    [],
    [{"op": "delete", "n": 99}],
    [{"op": "replace", "n": 1, "text": "Done"}, {"op": "replace_text", "find": "not there", "with": "x"}],
])
def test_a_refused_edit_stores_nothing(store, edits):
    doc_id = agreement(store)["doc_id"]
    before = files_under(store.root)
    with pytest.raises(Refused):
        docx_server.edit(store, doc_id, 0, edits)
    assert store.get(doc_id).version == 0 and files_under(store.root) == before
    assert everything(store, doc_id)[0]["text"] == "Services agreement"


def test_a_failed_output_check_stores_nothing_and_says_so(store, monkeypatch):
    doc_id = agreement(store)["doc_id"]
    before = files_under(store.root)
    seen = []
    def failing(data, baseline=None):
        seen.append(baseline)
        raise package_check.CheckFailed("The body does not end well.")
    monkeypatch.setattr(package_check, "check", failing)
    with pytest.raises(Refused) as caught:
        docx_server.edit(store, doc_id, 0, [{"op": "replace", "n": 1, "text": "New"}])
    assert caught.value.reason == ("The change was not stored: The body does not end well. The document is "
                                   "unchanged at version 0.")
    assert seen == [store.latest_bytes(doc_id)]
    with pytest.raises(Refused, match="not made: The body does not end well"):
        docx_server.new(store, "b", [])
    assert seen[1] is None and files_under(store.root) == before


def test_a_result_that_does_not_read_again_is_not_stored(store, monkeypatch):
    doc_id = agreement(store)["doc_id"]
    real, calls = reading.items, []
    def items(document):
        calls.append(1)
        if len(calls) > 1:
            raise KeyError("x")
        return real(document)
    monkeypatch.setattr(reading, "items", items)
    with pytest.raises(Refused, match="not stored: .*KeyError.*unchanged at version 0"):
        docx_server.edit(store, doc_id, 0, [{"op": "replace", "n": 1, "text": "New"}])
    assert store.get(doc_id).version == 0


def test_a_fault_the_file_came_with_does_not_block_an_edit(store, tmp_path):
    source = simple_docx()
    xml = parts_of(source)["word/document.xml"].replace(
        b"<w:p><w:r><w:t>Two", b'<w:p><w:pPr><w:pStyle w:val="Gone"/></w:pPr><w:r><w:t>Two')
    source = rezip(source, {"word/document.xml": xml})
    assert package_check.faults(source)
    doc_id = docx_server.open_file(store, in_handoff(tmp_path, "a.docx", source))["doc_id"]
    assert docx_server.edit(store, doc_id, 0, [{"op": "replace", "n": 1, "text": "Uno"}])["version"] == 1


# ---------------------------------------------------------------- what the result shows

def test_the_items_are_the_changed_ones_and_two_either_side(store):
    doc_id = agreement(store)["doc_id"]
    out = docx_server.edit(store, doc_id, 0, [{"op": "replace", "n": 4, "text": "Changed"}])
    assert [i["n"] for i in out["items"]] == [2, 3, 4, 5, 6] and out["items"][2]["text"] == "Changed"
    assert "renumbered" not in out


def test_renumbered_names_the_items_whose_number_moved(store):
    doc_id = agreement(store)["doc_id"]
    out = docx_server.edit(store, doc_id, 0, [
        {"op": "insert", "before": 3, "blocks": [{"text": "Definitions", "list": "clauses", "level": 1}]}])
    assert [i["n"] for i in out["items"]] == [1, 2, 3, 4, 5]
    assert out["renumbered"] == "items 4 to 7"          # (a) in item 8 and the last line keep theirs
    late = docx_server.edit(store, doc_id, 1, [{"op": "insert", "at": "end", "blocks": [{"text": "End"}]}])
    assert "renumbered" not in late


def test_renumbered_sees_a_number_inside_a_table(store):
    made = docx_server.new(store, "t", [
        {"text": "One", "list": "numbers"},
        {"type": "table", "rows": [[[{"text": "In a cell", "list": "numbers"}]]]},
        {"text": "End"}])
    out = docx_server.edit(store, made["doc_id"], 0, [{"op": "delete", "n": 1}])
    assert out["renumbered"] == "items 1 to 1" and out["deleted"] == 1


def test_an_item_without_any_paragraph_does_not_stop_the_comparison():
    table = {"n": 1, "type": "table", "rows": [[[]], []]}
    numbered = [{"n": 2, "text": "A", "number": "1"}], [{"n": 2, "text": "A", "number": "2"}]
    assert docx_server._renumbered([table, *numbered[0]], [table, *numbered[1]], set()) == "items 2 to 2"


def test_the_report_of_what_was_dropped_is_in_the_result(store, tmp_path):
    doc_id = docx_server.open_file(store, in_handoff(tmp_path, "m.docx", marked_docx()))["doc_id"]
    out = docx_server.edit(store, doc_id, 0, [
        {"op": "replace", "n": 1, "text": "No fee."}, {"op": "replace", "n": 2, "text": "Notice of a year."}])
    assert out["dropped"] == [{"n": 2, "what": ["change"]}]
    assert out["touched_marks"] == [{"n": 1, "what": ["comment"]}, {"n": 2, "what": ["change"]}]


def test_a_long_result_stops_and_says_where_to_read_on(store):
    doc_id = docx_server.new(store, "long", [{"text": "Start"}])["doc_id"]
    out = docx_server.edit(store, doc_id, 0, [
        {"op": "insert", "at": "end", "blocks": [{"text": f"{n} " + "word " * 200} for n in range(60)]}])
    assert len(json.dumps(out, ensure_ascii=False)) < 25_000
    assert out["next_start"] == out["items"][-1]["n"] + 1 and out["items_total"] == 61


# ---------------------------------------------------------------- new_docx

def test_new_on_a_base_keeps_its_look_and_replaces_its_text(store, tmp_path):
    path = in_handoff(tmp_path, "base.docx", base_file())
    made = docx_server.new(store, "letter.docx", [{"text": "Scope", "list": "house"}], base_path=path)
    assert texts(made["items"]) == ["Scope"] and made["items"][0]["number"] == "Article 1"
    assert made["lists"]["house"] == ["Article 1", "1.1"]
    assert made["header"] == {"other": "Fennick Holding"} and made["footer"] == {"other": "Page <page/> of <pages/>"}
    assert "dropped" not in made
    with pytest.raises(Refused, match="base file sets the page"):
        docx_server.new(store, "letter", [], base_path=path, page={"size": "A4"})


def test_new_on_a_base_with_header_and_footer(store, tmp_path):
    path = in_handoff(tmp_path, "base.docx", base_file())
    made = docx_server.new(store, "letter", [{"text": "Scope"}], base_path=path, header="",
                           footer={"first": "", "other": "<page/>"})
    assert made["header"] == {"first": "", "other": ""} and made["footer"] == {"first": "", "other": "<page/>"}


def test_new_says_what_a_header_of_the_base_lost(store, tmp_path):
    document = docx.Document(io.BytesIO(base_file()))
    p = document.sections[0].header.paragraphs[0]._p
    p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr=" DATE "><w:r><w:t>today</w:t></w:r></w:fldSimple>'))
    path = in_handoff(tmp_path, "base.docx", saved(document))
    made = docx_server.new(store, "letter", [], base_path=path, header="Draft")
    assert made["dropped"] == [{"part": "header.other", "what": ["field"]}]


def test_new_refuses_a_base_that_is_no_word_file(store, tmp_path):
    with pytest.raises(Refused, match="PDF"):
        docx_server.new(store, "a", [], base_path=in_handoff(tmp_path, "b.pdf", b"%PDF-1.7"))
    with pytest.raises(Refused, match="handoff"):
        docx_server.new(store, "a", [], base_path="/etc/hostname")
    assert files_under(store.root + "/documents") == []


def test_new_without_blocks_is_one_empty_paragraph(store):
    assert docx_server.new(store, "empty", [])["items"] == [{"n": 1, "text": ""}]


# ---------------------------------------------------------------- as served

def test_the_served_tools_answer_with_json(store):
    made = call("new_docx", filename="a", blocks=[{"text": "See clause 4.2."}])
    assert call("read_docx", doc_id=made["doc_id"], contains="4.2")["items"] == [{"n": 1, "text": "See clause 4.2."}]
    # a name or phrase that reads as JSON arrives as the text it is
    assert call("read_docx", doc_id=made["doc_id"], contains="null")["items"] == []


def test_an_undeclared_argument_is_refused(store):
    doc_id = agreement(store)["doc_id"]
    with pytest.raises(ToolError, match="page_number"):
        call("read_docx", doc_id=doc_id, page_number=2)
    with pytest.raises(ToolError, match="verison"):
        call("export_docx", doc_id=doc_id, verison=0)
    with pytest.raises(ToolError, match="doc_id"):
        call("list_docx_documents", doc_id=doc_id)


def test_an_unknown_document_is_refused(store):
    for name, more in [("read_docx", {}), ("edit_docx", {"version": 0, "edits": [{"op": "delete", "n": 1}]}),
                       ("undo_docx_edit", {}), ("export_docx", {}), ("send_docx_to_chat", {})]:
        with pytest.raises(ToolError, match="no open document"):
            call(name, doc_id="0" * 16, **more)


def test_any_other_failure_names_its_type_only(store, monkeypatch):
    def broken(*a, **k): raise ZeroDivisionError("private words of a document")
    monkeypatch.setattr(reading, "read", broken)
    with pytest.raises(ToolError) as caught:
        call("read_docx", doc_id=agreement_id(store))
    assert str(caught.value).endswith(": The docx plugin failed on this call: ZeroDivisionError. Nothing was changed.")
    assert "private" not in str(caught.value)


def agreement_id(store):
    return store.create("a", simple_docx()).id


# ---------------------------------------------------------------- the chat

def test_send_to_chat(store, casa_dirs, monkeypatch):
    seen = {}
    def deposit(slot, path, **kw):
        seen.update(kw, slot=slot, data=open(path, "rb").read())
        return REFERENCE
    monkeypatch.setattr(delivery, "_deposit_file", deposit)
    doc_id = agreement(store)["doc_id"]
    sent = call("send_docx_to_chat", doc_id=doc_id, caption="For review", version=0)
    assert sent == {"file": REFERENCE, "handoff_path": sent["handoff_path"], "sent_as": "agreement.docx", "version": 0}
    assert seen["kind"] == "office" and seen["caption"] == "For review"
    assert seen["data"] == store.latest_bytes(doc_id) == casa_handoff.capture(sent["handoff_path"])[1]
    with pytest.raises(ToolError, match="at version 0, not 1"):
        call("send_docx_to_chat", doc_id=doc_id, version=1)


def test_a_failed_send_is_a_plain_refusal(store, casa_dirs, monkeypatch):
    def refuse(*a, **k): raise casa_broker.DepositFailed("unavailable")
    monkeypatch.setattr(delivery, "_deposit_file", refuse)
    with pytest.raises(ToolError, match="nothing was sent"):
        call("send_docx_to_chat", doc_id=agreement_id(store))
    assert files_under(casa_dirs.outbox) == files_under(casa_dirs.handoff) == []


def test_a_deposit_names_the_call_it_belongs_to(store, casa_dirs, monkeypatch):
    seen = []
    def deposit(*a, **k):
        seen.append(casa_broker.call_id())
        return REFERENCE
    monkeypatch.setattr(delivery, "_deposit_file", deposit)
    tool = docx_server.mcp._tool_manager.get_tool("send_docx_to_chat")
    ctx = types.SimpleNamespace(request_context=types.SimpleNamespace(meta={casa_broker.CALL_ID_KEY: "toolu_1"}))
    asyncio.run(tool.fn(ctx=ctx, doc_id=agreement_id(store)))
    assert seen == ["toolu_1"] and casa_broker.call_id() is None


# ---------------------------------------------------------------- the listing and the erase

def test_the_listing_says_what_the_erase_would_delete_and_gives_no_id(store):
    assert call("list_docx_documents") == {"documents": [], "total": 0}
    doc_id = agreement(store)["doc_id"]
    docx_server.edit(store, doc_id, 0, [{"op": "delete", "n": 8}])
    other = store.create("other", simple_docx()).id
    out = call("list_docx_documents")
    assert set(out) == {"documents", "total"} and out["total"] == len(out["documents"]) == 2
    assert {(d["filename"], d["version"], d["versions"]) for d in out["documents"]} == {
        ("agreement.docx", 1, 2), ("other.docx", 0, 1)}
    text = json.dumps(out)
    assert "doc_id" not in text and doc_id not in text and other not in text
    assert not re.search("[0-9a-f]{16}", text)
    assert call("erase_docx_documents")["documents_removed"] == out["total"]


def test_the_listing_counts_what_it_cannot_read(store):
    agreement(store)
    with open(os.path.join(store.root, "documents", "stray.tmp"), "wb"):
        pass
    out = call("list_docx_documents")
    assert out["total"] == 1 and out["unreadable"] == 1


def test_erase(store):
    doc_id = agreement(store)["doc_id"]
    out = call("erase_docx_documents")
    assert out["erasure"] == "complete" and out["documents_removed"] == 1
    assert "Deleted 1 working document" in out["report"] and "already exported or sent" in out["report"]
    assert files_under(store.root + "/documents") == []
    with pytest.raises(Refused, match="no open document"):
        docx_server.read(store, doc_id)
    assert "no working documents" in call("erase_docx_documents")["report"]


def test_an_erase_that_leaves_something_is_incomplete(store, monkeypatch):
    monkeypatch.setattr(type(store), "erase_documents", lambda self: (0, ["stuck"]))
    out = docx_server.erase(store)
    assert out["erasure"] == "incomplete" and "documents/stuck" in out["report"]


def test_without_a_data_folder_the_tools_say_so(monkeypatch):
    monkeypatch.delenv("CLAUDE_PLUGIN_DATA", raising=False)
    with pytest.raises(ToolError, match="CLAUDE_PLUGIN_DATA"):
        call("read_docx", doc_id="0" * 16)


# ---------------------------------------------------------------- the skill

def test_the_examples_of_the_skill_do_what_it_says(store):
    path = os.path.join(os.path.dirname(__file__), "..", "skills", "docx", "SKILL.md")
    with open(path, encoding="utf-8") as fh:
        make, edits = (json.loads(block) for block in re.findall(r"```json\n(.*?)```", fh.read(), re.S))
    made = docx_server.new(store, **make)
    assert made["items_total"] == 14
    assert {i["n"]: i["number"] for i in made["items"] if "number" in i} == {
        4: "(A)", 5: "(B)", 6: "1", 7: "1.1", 8: "(a)", 9: "(b)", 10: "2", 11: "2.1", 12: "2.2"}
    assert {edit["op"] for edit in edits} == {
        "insert", "replace", "delete", "set", "replace_text", "set_cell", "set_header", "set_footer"}
    out = docx_server.edit(store, made["doc_id"], 0, edits)
    assert out["version"] == 1 and out["deleted"] == 1 and out["replace_text"][0]["count"] == 3
    after = docx_server.read(store, made["doc_id"])
    assert after["header"] == {"first": "", "other": "FINAL"} and after["items_total"] == 15
    assert after["items"][9] == {"n": 10, "text": "answer questions by telephone.", "list": "clauses", "level": 3,
                                 "number": "(c)"}


def test_a_base_the_builder_cannot_work_on_is_refused_and_nothing_is_stored(store, tmp_path, monkeypatch):
    def broken(base, page):
        raise IndexError("no section")
    monkeypatch.setattr(docx_server.build, "new_document", broken)
    path = in_handoff(tmp_path, "base.docx", simple_docx())
    with pytest.raises(Refused) as exc:
        docx_server.new(store, "x", [{"text": "A"}], base_path=path)
    assert "cannot build on this base file" in exc.value.reason and "Nothing was stored" in exc.value.reason
    assert [f for f in files_under(os.environ["CLAUDE_PLUGIN_DATA"]) if not f.endswith(".lock")] == []


def test_an_edit_that_removes_a_link_does_not_leave_its_address_in_the_file(store, tmp_path):
    source = docx.Document()
    p = source.add_paragraph("See ")
    rel_id = source.part.relate_to("https://example.org/halvering-marsh", docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
                                   is_external=True)
    p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{rel_id}"><w:r><w:t>the site</w:t></w:r></w:hyperlink>'))
    source.add_paragraph("Last")
    opened = docx_server.open_file(store, in_handoff(tmp_path, "linked.docx", saved(source)))
    assert b"halvering-marsh" in b"".join(parts_of(store.latest_bytes(opened["doc_id"])).values())
    result = docx_server.edit(store, opened["doc_id"], 0, [{"op": "replace", "n": 1, "text": "See the annex"}])
    assert result["dropped"] == [{"n": 1, "what": ["link"]}]
    assert b"halvering-marsh" not in b"".join(parts_of(store.latest_bytes(opened["doc_id"])).values())
