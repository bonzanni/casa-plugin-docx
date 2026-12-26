"""Resolve both sides of tracked edits independently and compare with ordinary edits and the original."""
from __future__ import annotations

import io
import re
from zipfile import ZipFile

import docx
import pytest
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml import etree

import build
import edits
import inline
import package_check
import reading
import wml
from fixtures import saved
from refusal import Refused
from word import harness

AUTHOR = "Mira Okonjo"
TRACK = {"author": AUTHOR}
BY = 'w:author="Reviewer" w:date="2025-03-01T10:00:00Z"'
INS, DEL, ID, WHO = map(qn, ("w:ins", "w:del", "w:id", "w:author"))
W = nsdecls("w")
INSERT = dict(op="insert", after=1, blocks=[dict(text=t, level=1) for t in ("Term", "Scope")])
DELETE = dict(op="delete", n=2)
REPLACE = dict(op="replace", n=2, text="New <i>terms</i>")
MATCH = {"op": "replace_text", "find": "payment", "with": "fee"}
# Word groups adjacent revisions of the same kind and author, including paragraph marks.
CASES = {
    "insert": ([INSERT], 1),
    "delete": ([DELETE], 1),
    "range": ([dict(DELETE, n=1, to=3)], 1),
    "replace": ([REPLACE], 2),
    "single": ([dict(MATCH, n=1)], 2),
    "every": ([dict(MATCH, all=True)], 4),
    "combined": ([dict(DELETE, n=3), INSERT, REPLACE, dict(MATCH, n=4)], 6),
}


def clauses():
    document = build.new_document()
    blocks = [dict(text=t, list="clauses") for t in ("First <b>pay</b>ment due", "Costs", "Terms",
                                                     "Last <b>pay</b>ment due")]
    build.append(document, build.make(document, blocks, build.Lists(document, {"clauses": ["1."]}), []))
    return document


def copy_of(document):
    return docx.Document(io.BytesIO(saved(document)))


def accept_all(document, author=None):
    _resolve(document, DEL, author)


def reject_all(document, author=None):
    _resolve(document, INS, author)


def _resolve(document, discard, author):
    body = document.element.body
    join = []
    for change in reversed(list(body.iter(INS, DEL))):
        if author and change.get(WHO) != author:
            continue
        parent = change.getparent()
        if parent.tag == qn("w:rPr"):
            if change.tag == discard:
                join.append(parent.getparent().getparent())
        elif change.tag != discard:
            for child in list(change):
                if change.tag == DEL:
                    for t in child.iter(qn("w:delText"), qn("w:delInstrText")):
                        t.tag = qn("w:t" if t.tag == qn("w:delText") else "w:instrText")
                change.addprevious(child)
        parent.remove(change)
        # A link with no content left has no anchor text to carry into the next paragraph.
        if parent.tag == qn("w:hyperlink") and not len(parent):
            parent.getparent().remove(parent)
    for p in reversed(join):
        nxt = p.getnext()
        assert nxt.tag == wml.W_P
        for child in reversed(list(p)):
            if child.tag != qn("w:pPr"):
                nxt.insert(int(nxt.pPr is not None), child)
        p.getparent().remove(p)


def body_values(document):
    return [(inline.to_text(inline.read(p)[0]), p.style,
             etree.tostring(p.pPr.numPr) if p.pPr is not None and p.pPr.numPr is not None else None)
            for p in wml.paragraphs(document.element.body)]


def check_xml(document, report):
    data = saved(document)
    package_check.check(data)
    ids = []
    ours = 0
    with ZipFile(io.BytesIO(data)) as package:
        for name in package.namelist():
            if not name.endswith(".xml"):
                continue
            root = etree.fromstring(package.read(name))
            for el in root.iter(INS, DEL, qn("w:rPrChange")):
                ids.append(int(el.get(ID)))
                if el.tag in (INS, DEL):
                    assert el.get(WHO) in (AUTHOR, "Reviewer")
                    ours += el.get(WHO) == AUTHOR
                    assert re.fullmatch(r"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", el.get(qn("w:date")))
            for t in root.iter(qn("w:t"), qn("w:delText"), qn("w:instrText"), qn("w:delInstrText")):
                assert any(a.tag == DEL for a in t.iterancestors()) == (t.tag in (qn("w:delText"), qn("w:delInstrText")))
    assert len(set(ids)) == len(ids)
    assert report["tracked"] == dict(author=AUTHOR, changes=ours)
    assert "dropped" not in report and not report.get("anchors_moved")


def exercise(document, operations):
    original = copy_of(document)
    twin = copy_of(document)
    edits.apply(twin, operations)
    report = edits.apply(document, operations, track=TRACK)
    check_xml(document, report)
    accepted, rejected = copy_of(document), copy_of(document)
    accept_all(accepted)
    accept_all(twin)
    reject_all(rejected, AUTHOR)
    assert reading.items(accepted) == reading.items(twin)
    assert reading.items(rejected) == reading.items(original)
    assert body_values(rejected) == body_values(original)
    return report, accepted, rejected


@pytest.mark.parametrize("case", CASES)
def test_clauses(case):
    document = clauses()
    report, _, _ = exercise(document, CASES[case][0])
    items = reading.items(document)
    if case == "insert":
        assert [i["number"] for i in items] == [f"{n}." for n in range(1, 7)]
        assert [i.get("change") for i in items[1:3]] == ["inserted"] * 2
        assert report["tracked"]["changes"] == 4
    if case == "delete":
        assert items[1]["change"] == "deleted"
        assert [i.get("number") for i in items] == ["1.", None, "2.", "3."]
        assert report["elements"] == [document.paragraphs[1]._p]
    if case == "combined":
        assert report["elements"] == reading.item_elements(document)[1:]
    if case in ("single", "every"):
        assert report["replace_text"][0]["count"] == (1 if case == "single" else 2)
        assert len(document.paragraphs[0]._p.find(DEL)) == 2


@pytest.mark.parametrize("operation", [DELETE, REPLACE])
def test_comment(operation):
    document = clauses()
    document.styles.add_style("Comment Reference", WD_STYLE_TYPE.CHARACTER)
    document.add_comment(document.paragraphs[1].runs, "Check", author="Reviewer")
    # Keep a genuinely mixed-format destination: the reader compares text with the first
    # run, which after a join is the styled comment reference.
    document.paragraphs[2].add_run(" apply").font.name = "Serif"
    report, accepted, _ = exercise(document, [operation])
    assert report["touched_marks"] == [dict(n=2, what=["comment"])]
    assert len(accepted.comments) == 1
    p = accepted.paragraphs[1]._p
    for name in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        assert len(list(p.iter(qn("w:" + name)))) == 1
    if operation == REPLACE:
        tags = [etree.QName(c).localname for c in document.paragraphs[1]._p]
        assert tags == ["pPr", "commentRangeStart", "del", "ins", "commentRangeEnd", "r"]


def test_hyperlink_and_complex_field():
    document = clauses()
    p = document.paragraphs[1]._p
    link = parse_xml(f'<w:hyperlink {W} w:anchor="top"/>')
    link.append(p[-1])
    p.append(link)
    p.extend(inline.new_runs(inline.parse("<page/>\t<br/>")))
    exercise(document, [DELETE])
    assert link[0].tag == DEL
    assert len(list(p.iter(qn("w:delInstrText")))) == 1


@pytest.mark.parametrize("operation", [REPLACE, {"op": "replace_text", "find": "draft", "with": "final"}])
def test_other_reviewer(operation):
    document = clauses()
    p = document.paragraphs[1]._p
    p.append(parse_xml(f'<w:ins {W} w:id="71" {BY}><w:r><w:t>draft</w:t></w:r></w:ins>'))
    p.append(parse_xml(f'<w:del {W} w:id="72" {BY}><w:r><w:delText>old</w:delText></w:r></w:del>'))
    before = etree.tostring(document.element.body)
    report, _, rejected = exercise(document, [operation])
    assert p.find(INS).get(ID) == "71" and p.find(INS).find(DEL).get(WHO) == AUTHOR
    assert [el.get(ID) for el in p.findall(DEL) if el.get(WHO) == "Reviewer"] == ["72"]
    assert report["touched_marks"] == [dict(n=2, what=["change"])]
    assert etree.tostring(rejected.element.body) == before


def test_ids_above_annotations_in_opaque_footnotes():
    document = clauses()
    xml = (f'<w:footnotes {W}><w:footnote w:id="1"><w:p><w:bookmarkStart w:id="+812" w:name="note"/>'
           '<w:bookmarkEnd w:id="+812"/></w:p></w:footnote></w:footnotes>')
    part = Part(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, xml.encode(), document.part.package)
    document.part.relate_to(part, RT.FOOTNOTES)
    exercise(document, [REPLACE])
    assert min(int(el.get(ID)) for el in document.element.iter(INS, DEL)) == 813


def test_split_shares_ids_with_changes_above_header_bookmark():
    document = clauses()
    p = document.paragraphs[1]._p
    header = document.sections[0].header.paragraphs[0]._p
    header.append(parse_xml(f'<w:bookmarkStart {W} w:id="900" w:name="top"/>'))
    header.append(parse_xml(f'<w:bookmarkEnd {W} w:id="900"/>'))
    p[-1].get_or_add_rPr().append(parse_xml(f'<w:rPrChange {W} w:id="7" {BY}><w:rPr/></w:rPrChange>'))
    exercise(document, [{"op": "replace_text", "find": "ost", "with": " new "}])
    ids = [int(el.get(ID)) for el in p.iter(INS, DEL, qn("w:rPrChange"))]
    assert sorted(ids) == [7, 901, 902, 903, 904]
    assert not list(p.find(INS).iter(qn("w:rPrChange")))
    assert p.find(INS)[0].find(qn("w:t")).get(qn("xml:space")) == "preserve"


@pytest.mark.parametrize("text", ["", "a\tb", "<b>"])
def test_literal_replacement(text):
    exercise(clauses(), [dict(MATCH, n=1, **{"with": text})])


def test_search_sees_inserts_and_rewrites_in_the_same_call():
    document = clauses()
    report, _, _ = exercise(document, [INSERT, dict(REPLACE, text="Term"),
                                       {"op": "replace_text", "find": "Term", "with": "Date", "all": True}])
    assert report["replace_text"] == [dict(find="Term", count=3, skipped=0)]


def test_mark_order_and_existing_properties():
    document = clauses()
    p = document.paragraphs[1]._p
    p.pPr.append(parse_xml(f'<w:rPr {W}><w:ins w:id="88" {BY}/><w:b/></w:rPr>'))
    report, _, _ = exercise(document, [DELETE])
    assert report["touched_marks"] == [dict(n=2, what=["change"])]
    assert [el.tag for el in p.pPr.find(qn("w:rPr"))] == [INS, DEL, qn("w:b")]


def test_bookmark_and_mixed_comment_reference():
    document = clauses()
    document.styles.add_style("Comment Reference", WD_STYLE_TYPE.CHARACTER)
    document.add_comment(document.paragraphs[1].runs, "Check", author="Reviewer")
    p = document.paragraphs[1]._p
    p[-1].insert(1, parse_xml(f"<w:t {W}>extra</w:t>"))
    p.insert(1, parse_xml(f'<w:bookmarkStart {W} w:id="78" w:name="costs"/>'))
    p.append(parse_xml(f'<w:bookmarkEnd {W} w:id="78"/>'))
    exercise(document, [REPLACE])
    assert p[-1].tag == qn("w:bookmarkEnd")
    assert p[-2].find(qn("w:commentReference")) is not None
    assert not list(p[-2].iter(qn("w:t")))


def test_no_change():
    document = clauses()
    before = etree.tostring(document.element)
    report, _, _ = exercise(document, [dict(REPLACE, text="Costs")])
    assert report == dict(elements=[], tracked=dict(author=AUTHOR, changes=0))
    assert etree.tostring(document.element) == before


TABLE = dict(type="table", rows=[["x"]])
BREAK = dict(type="page_break")


def refused(document, operations, reason, track=TRACK):
    def parts():
        return {part.partname: part.blob for part in document.part.package.parts}

    before = parts()
    with pytest.raises(Refused, match=reason):
        edits.apply(document, operations, track=track)
    assert parts() == before


@pytest.mark.parametrize("track", [False, {}, {"author": ""}, {"author": 1}, {"author": "a\x00"}, dict(TRACK, extra=True)])
def test_bad_track(track):
    refused(clauses(), [INSERT], "author", track)


@pytest.mark.parametrize("bad", [
    dict(op="set", n=1, align="right"), dict(op="set_cell", n=5, row=1, col=1, text="x"),
    dict(op="set_header", text="x"), dict(op="set_footer", text="x"), dict(op="replace", n=1, block={}),
    dict(INSERT, blocks=[{}, TABLE]), dict(INSERT, blocks=[BREAK]), dict(DELETE, n=4, to=5), dict(DELETE, n=6),
])
def test_unsupported(bad):
    document = clauses()
    edits.apply(document, [dict(op="insert", at="end", blocks=[TABLE, BREAK, {}])])
    refused(document, [INSERT, bad], "without .*track")


@pytest.mark.parametrize("tag, reason", [
    ("w:sdt", "content control"), ("w:fldSimple", "simple field"), ("m:oMath", "equation"),
    ("w:moveFrom", "move"), ("w:moveTo", "move"), ("w:smartTag", "smart tag"), ("w:customXml", "custom XML"),
])
def test_cannot_wrap(tag, reason):
    document = clauses()
    document.paragraphs[1]._p.append(OxmlElement(tag))
    for op in (dict(DELETE, n=1, to=2), REPLACE):
        refused(document, [INSERT, op], reason)


def test_last_or_already_deleted():
    document = clauses()
    refused(document, [INSERT, dict(DELETE, to=4)], "last paragraph")
    exercise(document, [DELETE])
    refused(document, [INSERT, DELETE], "item 2 is already deleted")


@pytest.mark.word
@pytest.mark.skipif(not harness.available(), reason="needs Word")
def test_word():
    files, expected = {}, {}
    for case, (operations, count) in CASES.items():
        document, twin = clauses(), clauses()
        exercise(document, operations)
        edits.apply(twin, operations)
        files[case] = saved(document)
        expected[case] = [p.text for p in twin.paragraphs]
    results = harness.ask(files)
    for case, (_, count) in CASES.items():
        result = results[case]
        assert result["opened"], (case, result)
        assert result["revisions"] == count, (case, result)
        assert [p["text"] for p in result["accepted"]] == expected[case], case
