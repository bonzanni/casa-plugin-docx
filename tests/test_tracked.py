"""Resolve both sides of tracked edits independently and compare with ordinary edits and the original."""
from __future__ import annotations

import io
import re
from copy import deepcopy
from zipfile import ZipFile

import docx
import pytest
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph
from lxml import etree

import build
import edits
import inline
import package_check
import reading
import tracked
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


def test_the_splits_and_the_changes_of_several_matches_share_one_run_of_ids():
    document = clauses()
    p = document.paragraphs[1]._p
    p[-1].get_or_add_rPr().append(parse_xml(f'<w:rPrChange {W} w:id="7" {BY}><w:rPr/></w:rPrChange>'))
    report, _, _ = exercise(document, [{"op": "replace_text", "n": 2, "find": "s", "with": "z", "all": True}])
    assert report["replace_text"] == [dict(find="s", count=2, skipped=0)]
    ids = sorted(int(el.get(ID)) for el in p.iter(INS, DEL, qn("w:rPrChange")))
    assert ids == [7, *range(8, 8 + len(ids) - 1)] and len(ids) == 8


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


# ---------------------------------------------------------------- a tracked replace_text moves no run past anything

SETTLE = {"op": "replace_text", "find": "pay the", "with": "settle a"}


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def sentence(document, inner: str):
    """A paragraph with this content at the end of the body."""
    p = parse_xml(f"<w:p {W}>{inner}</w:p>")
    build.append(document, [p])
    return p


def commented(document, p, first: int, last: int) -> None:
    """A comment from run ``first`` to run ``last`` of the paragraph; its reference stands at the end."""
    if "Comment Reference" not in [style.name for style in document.styles]:
        document.styles.add_style("Comment Reference", WD_STYLE_TYPE.CHARACTER)
    runs = Paragraph(p, None).runs
    document.add_comment(runs[first:last + 1], "Check", author="Reviewer")
    p.append(next(r for r in p.findall(qn("w:r")) if r.find(qn("w:commentReference")) is not None))


def start_between(document):
    p = sentence(document, run("pay ") + run("the") + run(" fee"))
    commented(document, p, 1, 2)
    return p


def end_between(document):
    p = sentence(document, run("pay ") + run("the") + run(" fee"))
    commented(document, p, 0, 0)
    return p


def bookmark_between(document):
    return sentence(document, run("pay ") + '<w:bookmarkStart w:id="78" w:name="fee"/>' + run("the") + run(" fee")
                    + '<w:bookmarkEnd w:id="78"/>')


def bookmark_end_and_note_between(document):
    return sentence(document, '<w:bookmarkStart w:id="78" w:name="pay"/>' + run("pay ") + '<w:bookmarkEnd w:id="78"/>'
                    + "<!--kept-->" + run("the") + '<w:proofErr w:type="spellStart"/>' + run(" fee"))


def canonical(el) -> bytes:
    return etree.tostring(el, method="c14n")


def undone(p, author: str = AUTHOR) -> None:
    """Reject what the author did in the paragraph: what they inserted goes, what they deleted is text again
    where it stands."""
    for change in [el for el in p.iter(INS) if el.get(WHO) == author]:
        change.getparent().remove(change)
    for change in [el for el in p.iter(DEL) if el.get(WHO) == author]:
        for text in change.iter(qn("w:delText")):
            text.tag = qn("w:t")
        for child in list(change):
            change.addprevious(child)
        change.getparent().remove(change)


def taken(p, author: str = AUTHOR):
    """A copy of the paragraph with what the author did accepted: what they deleted goes, what they inserted
    stays where it stands."""
    p = deepcopy(p)
    for change in [el for el in p.iter(DEL) if el.get(WHO) == author]:
        change.getparent().remove(change)
    for change in [el for el in p.iter(INS) if el.get(WHO) == author]:
        for child in list(change):
            change.addprevious(child)
        change.getparent().remove(change)
    return p


def said(p) -> str:
    return "".join(t.text for t in p.iter(qn("w:t")))


def layout(p) -> list[str]:
    """The text of the paragraph and what stands between it, in order: text that touches is one text."""
    out = []
    for el in p.iter():
        if el.tag in (qn("w:t"), qn("w:delText")):
            if out and not out[-1].startswith("<"):
                out[-1] += el.text
            else:
                out.append(el.text)
        elif isinstance(el.tag, str) and el.tag in (qn("w:commentRangeStart"), qn("w:commentRangeEnd"),
                                                     qn("w:commentReference"), qn("w:bookmarkStart"),
                                                     qn("w:bookmarkEnd")):
            out.append(f"<{etree.QName(el).localname}>")
    return out


@pytest.mark.parametrize("shape", [start_between, end_between, bookmark_between, bookmark_end_and_note_between])
def test_replace_text_with_something_between_its_runs_is_undone_exactly(shape):
    document = clauses()
    p = shape(document)
    twin = copy_of(document)
    before, places = canonical(p), layout(p)
    report = edits.apply(document, [SETTLE], track=TRACK)
    check_xml(document, report)
    assert report["tracked"] == dict(author=AUTHOR, changes=3)       # two stretches deleted, one text inserted
    assert [el.tag for el in p.iter(INS, DEL)] == [DEL, INS, DEL]
    assert [said(el) for el in p.iter(INS)] == ["settle a"]
    edits.apply(twin, [SETTLE])
    accepted = taken(p)
    assert said(accepted) == said(twin.element.body.findall(qn("w:p"))[-1]) == "settle a fee"
    assert layout(accepted) == [{"pay ": "settle a", "the fee": " fee"}.get(text, text) for text in places]
    undone(p)
    assert canonical(p) == before


def test_replace_text_from_before_a_comment_into_it_leaves_the_comment_on_its_text():
    # the split of "the fee" stays after rejecting, so the comparison is by what stands where
    document = clauses()
    p = sentence(document, run("pay ") + run("the fee"))
    commented(document, p, 1, 1)
    places = layout(p)
    assert places == ["pay ", "<commentRangeStart>", "the fee", "<commentRangeEnd>", "<commentReference>"]
    report = edits.apply(document, [SETTLE], track=TRACK)
    check_xml(document, report)
    assert layout(taken(p)) == ["settle a", "<commentRangeStart>", " fee", "<commentRangeEnd>", "<commentReference>"]
    undone(p)
    assert layout(p) == places


OTHERS = f'<w:ins w:id="71" {BY}>'


@pytest.mark.parametrize("inner, tags", [
    (run("pay ") + f'{OTHERS}{run("the")}</w:ins>' + run(" fee"), ["del", "ins", "ins", "r"]),
    (f'{OTHERS}{run("pay ")}</w:ins>' + run("the") + run(" fee"), ["ins", "del", "r"]),
    (f'<w:hyperlink w:anchor="top">{run("pay ")}</w:hyperlink>' + run("the") + run(" fee"), ["hyperlink", "del", "r"]),
    (run("pay ") + f'<w:hyperlink w:anchor="top">{run("the")}</w:hyperlink>' + run(" fee"),
     ["del", "ins", "hyperlink", "r"]),
    (run("pay ") + "<w:r/>" + run("the") + run(" fee"), ["del", "ins", "r", "del", "r"]),
])
def test_runs_that_do_not_stand_side_by_side_are_deleted_each_where_it_stands(inner, tags):
    document = clauses()
    p = sentence(document, inner)
    before = canonical(p)
    marker = tracked.Marker(document, AUTHOR)
    tracked.replace_runs([r for r in p.iter(qn("w:r")) if len(r)][:2], "settle a", marker)
    assert marker.changes == 3 and [etree.QName(child).localname for child in p] == tags
    package_check.check(saved(document))
    assert said(taken(p)) == "settle a fee"
    undone(p)
    assert canonical(p) == before


@pytest.mark.parametrize("inner", [
    run("pay ") + f'{OTHERS}{run("the")}</w:ins>' + run(" fee"),
    f'<w:hyperlink w:anchor="top">{run("pay ")}</w:hyperlink>' + run("the") + run(" fee"),
])
def test_a_call_finds_no_match_from_one_parent_into_another(inner):
    document = clauses()
    p = sentence(document, inner)
    before = canonical(p)
    with pytest.raises(Refused, match="'pay the' was not found in the document. It occurs 1 time"):
        edits.apply(document, [SETTLE], track=TRACK)
    assert canonical(p) == before


def test_runs_side_by_side_share_one_deletion():
    document = clauses()
    p = sentence(document, run("pay ") + run("the") + run(" fee"))
    report = edits.apply(document, [SETTLE], track=TRACK)
    assert report["tracked"]["changes"] == 2 and [len(el) for el in p.iter(DEL)] == [2]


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


# ---------------------------------------------------------------- a rewritten paragraph and its comment

REFERENCE_RUN = '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="7"/></w:r>'


def paragraph_of(document, inner: str):
    p = parse_xml(f"<w:p {W}>{inner}</w:p>")
    document.element.body.insert(0, p)
    return p


@pytest.mark.parametrize("inner, accepted, rejected", [
    # Google's export: an empty run with a look of its own after the reference
    ('<w:commentRangeStart w:id="7"/><w:r><w:t>Old text</w:t></w:r><w:commentRangeEnd w:id="7"/>' + REFERENCE_RUN
     + '<w:r><w:rPr><w:b/></w:rPr></w:r>',
     ["<commentRangeStart>", "New", "<commentRangeEnd>", "<commentReference>"],
     ["<commentRangeStart>", "Old text", "<commentRangeEnd>", "<commentReference>"]),
    # the comment is on a part of the text: once accepted it is on the new text, as after a plain edit
    ('<w:r><w:t xml:space="preserve">Old </w:t></w:r><w:commentRangeStart w:id="7"/><w:r><w:t>text</w:t></w:r>'
     '<w:commentRangeEnd w:id="7"/>' + REFERENCE_RUN + '<w:r><w:t xml:space="preserve"> here</w:t></w:r>',
     ["<commentRangeStart>", "New", "<commentRangeEnd>", "<commentReference>"],
     ["Old ", "<commentRangeStart>", "text", "<commentRangeEnd>", "<commentReference>", " here"]),
    # a range that began in an earlier paragraph and ends in this one
    ('<w:r><w:t>Old</w:t></w:r><w:commentRangeEnd w:id="7"/>' + REFERENCE_RUN + '<w:r><w:t xml:space="preserve"> text</w:t></w:r>',
     ["New", "<commentRangeEnd>", "<commentReference>"],
     ["Old", "<commentRangeEnd>", "<commentReference>", " text"]),
    # no anchor at all
    ('<w:r><w:t>Old text</w:t></w:r>', ["New"], ["Old text"]),
])
def test_a_rewritten_paragraph_keeps_its_comment_on_the_text_either_way(inner, accepted, rejected):
    document = clauses()
    p = paragraph_of(document, inner)
    report = edits.apply(document, [dict(op="replace", n=1, text="New")], track=TRACK)
    assert report["tracked"]["author"] == AUTHOR
    assert layout(taken(p)) == accepted
    undone(p)
    assert layout(p) == rejected


def test_a_reference_that_stood_before_the_text_of_its_run_stays_before_it():
    document = clauses()
    p = paragraph_of(document, '<w:commentRangeStart w:id="7"/><w:r><w:t>ABC</w:t></w:r><w:commentRangeEnd w:id="7"/>'
                               '<w:r><w:commentReference w:id="7"/><w:t>tail</w:t></w:r>')
    edits.apply(document, [dict(op="replace", n=1, text="New")], track=TRACK)
    undone(p)
    assert layout(p) == ["<commentRangeStart>", "ABC", "<commentRangeEnd>", "<commentReference>", "tail"]


def test_references_at_both_ends_of_one_run_stay_on_their_sides():
    document = clauses()
    p = paragraph_of(document, '<w:r><w:commentReference w:id="7"/><w:t>middle</w:t><w:commentReference w:id="8"/></w:r>')
    edits.apply(document, [dict(op="replace", n=1, text="New")], track=TRACK)
    undone(p)
    assert layout(p) == ["<commentReference>", "middle", "<commentReference>"]


@pytest.mark.parametrize("operation", [dict(op="replace", n=1, text="New"), dict(op="delete", n=1)])
def test_a_reference_after_a_mark_that_prints_nothing_still_stands_before_the_text(operation):
    document = clauses()
    p = paragraph_of(document, '<w:r><w:lastRenderedPageBreak/><w:commentReference w:id="7"/>'
                               '<w:t>The fee is due.</w:t></w:r>')
    edits.apply(document, [operation], track=TRACK)
    undone(p)
    assert layout(p) == ["<commentReference>", "The fee is due."]


def test_an_empty_text_before_a_reference_is_not_the_text_of_the_run():
    document = clauses()
    p = paragraph_of(document, '<w:r><w:t></w:t><w:commentReference w:id="7"/><w:t>The fee is due.</w:t></w:r>')
    edits.apply(document, [dict(op="replace", n=1, text="New")], track=TRACK)
    undone(p)
    order = [el.tag for el in p.iter(qn("w:t"), qn("w:commentReference")) if el.tag != qn("w:t") or el.text]
    assert order == [qn("w:commentReference"), qn("w:t")]


@pytest.mark.parametrize("operation", [dict(op="replace", n=1, text="New"), dict(op="delete", n=1)])
@pytest.mark.parametrize("run", [
    '<w:t> </w:t><w:commentReference w:id="7"/><w:t>abc</w:t>',
    '<!--note--><w:commentReference w:id="7"/><w:t>abc</w:t>',
    '<w:t><!--mark-->abc</w:t><w:commentReference w:id="7"/><w:t>def</w:t>',
    '<w:t>a</w:t><w:commentReference w:id="7"/><w:t>b</w:t><w:tab/><w:commentReference w:id="8"/><w:t>c</w:t>',
])
def test_a_run_is_cut_at_its_references_and_nothing_changes_place(run, operation):
    """Whatever the run holds beside the references: after rejecting, its elements stand in the order they
    stood in, each with what it held."""
    def order(p):
        return [(etree.QName(el).localname, "".join(el.itertext())) for r in p.iter(qn("w:r")) for el in r
                if isinstance(el.tag, str) and el.tag != qn("w:rPr")]
    document = clauses()
    p = paragraph_of(document, f'<w:r><w:rPr><w:b/></w:rPr>{run}</w:r>')
    before = order(p)
    edits.apply(document, [operation], track=TRACK)
    assert not [el for el in p.iter(qn("w:commentReference")) if any(a.tag == DEL for a in el.iterancestors())]
    undone(p)
    assert order(p) == before
    assert all(r.find(qn("w:rPr") + "/" + qn("w:b")) is not None for r in p.iter(qn("w:r")))


def test_each_piece_of_a_run_cut_at_a_reference_keeps_the_formatting_revision_under_its_own_id():
    document = clauses()
    change = f'<w:rPrChange w:id="40" {BY}><w:rPr/></w:rPrChange>'
    p = paragraph_of(document, f'<w:r><w:rPr><w:b/>{change}</w:rPr><w:t>a</w:t><w:commentReference w:id="7"/>'
                               '<w:t>b</w:t></w:r>')
    edits.apply(document, [dict(op="delete", n=1)], track=TRACK)
    ids = [el.get(ID) for el in p.iter(qn("w:rPrChange"))]
    assert len(ids) == 3 and len(set(ids)) == 3 and "40" in ids
    every = [el.get(ID) for el in document.element.body.iter(INS, DEL, qn("w:rPrChange"))]
    assert len(set(every)) == len(every)


@pytest.mark.parametrize("operation", [dict(op="replace", n=1, text="New"), dict(op="delete", n=1)])
def test_a_reference_wrapped_inside_a_run_is_refused_and_the_paragraph_is_left_alone(operation):
    document = clauses()
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    p = paragraph_of(document, f'<w:r {mc}><w:t>a</w:t><mc:AlternateContent><mc:Choice Requires="w14">'
                               '<w:commentReference w:id="7"/></mc:Choice><mc:Fallback>'
                               '<w:commentReference w:id="7"/></mc:Fallback></mc:AlternateContent><w:t>b</w:t></w:r>')
    before = canonical(p)
    with pytest.raises(Refused, match="comment's mark inside another element"):
        edits.apply(document, [operation], track=TRACK)
    assert canonical(p) == before


def test_the_check_of_a_tracked_rewrite_does_not_depend_on_what_an_earlier_edit_of_the_call_will_do():
    document = clauses()
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    p = paragraph_of(document, f'<w:r {mc}><w:t>Costs </w:t><mc:AlternateContent><mc:Choice Requires="w14">'
                               '<w:commentReference w:id="7"/></mc:Choice></mc:AlternateContent></w:r>')
    same, before = inline.to_text(inline.read(p)[0]), canonical(document.element.body)
    with pytest.raises(Refused, match="comment's mark inside another element"):
        edits.apply(document, [dict(op="replace_text", find="Costs", **{"with": "Fees"}, all=True),
                               dict(op="replace", n=1, text=same)], track=TRACK)
    assert canonical(document.element.body) == before


def test_a_tracked_rewrite_with_the_same_text_changes_nothing_also_where_a_deletion_would_be_refused():
    document = clauses()
    p = paragraph_of(document, '<w:r><w:t>Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r>'
                               '</w:fldSimple>')
    same, before = inline.to_text(inline.read(p)[0]), canonical(document.element.body)
    report = edits.apply(document, [dict(op="replace", n=1, text=same)], track=TRACK)
    assert canonical(document.element.body) == before and report["tracked"]["changes"] == 0
    # an earlier replace_text of the call may change the paragraph first: then the rewrite is checked
    with pytest.raises(Refused, match="simple field"):
        edits.apply(document, [dict(op="replace_text", find="Costs", **{"with": "Fees"}, all=True),
                               dict(op="replace", n=1, text=same)], track=TRACK)
    assert canonical(document.element.body) == before
