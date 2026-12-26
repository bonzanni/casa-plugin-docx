"""The edits of one call: where they land, what they leave alone, what they keep and what they report."""
from __future__ import annotations

import io
import random
import zipfile

import docx
import pytest
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph
from lxml import etree

import build
import edits
import headers
import inline
import package_check
import reading
import tracked
import wml
from fixtures import saved
from refusal import Refused

W = nsdecls("w")
BY = 'w:author="Reviewer" w:date="2026-12-25T12:00:00Z"'
CLAUSES = ["1.", "1.1", "(a)"]
TABLE = [["Item", "Fee"], ["Advice", "100"]]
AGREEMENT = ["Agreement", "1. Services", "1.1 Scope", "(a) first", "(b) second", "2. Fees", "2.1 Amount", TABLE,
             "Closing"]


# ---------------------------------------------------------------- documents and what they show

def reopened(document):
    return docx.Document(io.BytesIO(saved(document)))


def written(blocks, define=None):
    """A document of these blocks, as it is when loaded from its file."""
    document = build.new_document()
    build.append(document, build.make(document, blocks, build.Lists(document, define), []))
    return reopened(document)


def agreement():
    """Nine items: a title, numbered clauses on three levels, a table, a closing line."""
    return written([
        {"text": "Agreement", "style": "Title"},
        {"text": "Services", "list": "clauses"},
        {"text": "Scope", "list": "clauses", "level": 2},
        {"text": "first", "list": "clauses", "level": 3},
        {"text": "second", "list": "clauses", "level": 3},
        {"text": "Fees", "list": "clauses"},
        {"text": "Amount", "list": "clauses", "level": 2},
        {"type": "table", "rows": TABLE},
        {"text": "Closing"},
    ], {"clauses": CLAUSES})


def plain(count: int):
    return written([{"text": f"P{k}"} for k in range(1, count + 1)])


def para(document, inner: str):
    """A paragraph with this content at the end of the body."""
    p = parse_xml(f"<w:p {W}>{inner}</w:p>")
    build.append(document, [p])
    return p


def run_xml(text: str, properties: str = "") -> str:
    rpr = f"<w:rPr>{properties}</w:rPr>" if properties else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{text}</w:t></w:r>'


def field_xml(code: str, result: str) -> str:
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            f"<w:r><w:t>{result}</w:t></w:r>"
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def comment_on(document, first, last=None):
    """A comment from run ``first`` to run ``last`` (python-docx runs)."""
    if "Comment Reference" not in [s.name for s in document.styles]:
        # python-docx marks a comment in this style and does not add it, as Word does
        document.styles.add_style("Comment Reference", WD_STYLE_TYPE.CHARACTER)
    return document.add_comment(runs=[first, last or first], text="Is this right?", author="Reviewer", initials="R")


def items(document):
    return reading.items(document)


def shown(document) -> list:
    """Each item as an agent reads it: the number and the text, a table's rows, a page break."""
    out = []
    for item in items(document):
        if item.get("type") == "table":
            out.append(item["rows"])
        elif item.get("type") == "page_break":
            out.append("<page break>")
        else:
            out.append(f'{item["number"]} {item["text"]}' if "number" in item else item["text"])
    return out


def element(document, n: int):
    return reading.item_elements(document)[n - 1]


def tags(el) -> list[str]:
    return [etree.QName(child).localname for child in el]


def holds_reference(r) -> bool:
    return r.find(qn("w:commentReference")) is not None


def apply(document, edit_list, **more) -> dict:
    """Apply the edits; the stored file must pass the output check, open again and read the same."""
    report = edits.apply(document, edit_list, **more)
    data = saved(document)
    package_check.check(data)
    assert shown(docx.Document(io.BytesIO(data))) == shown(document)
    listed = reading.item_elements(document)
    assert all(any(el is item for item in listed) for el in report["elements"])
    return report


def refused(document, edit_list, match: str, **more) -> None:
    with pytest.raises(Refused, match=match):
        edits.apply(document, edit_list, **more)


# ---------------------------------------------------------------- each edit alone

def test_the_agreement_reads_as_written():
    assert shown(agreement()) == AGREEMENT


def test_insert_after_before_start_end():
    for where, at in (({"after": 3}, 3), ({"before": 4}, 3), ({"at": "start"}, 0), ({"at": "end"}, 9),
                      ({"after": 9}, 9), ({"before": 1}, 0), ({"after": 8}, 8)):
        document = agreement()
        report = apply(document, [{"op": "insert", **where, "blocks": [{"text": "New"}, {"text": "Newer"}]}])
        assert shown(document) == AGREEMENT[:at] + ["New", "Newer"] + AGREEMENT[at:]
        assert report == {"elements": [element(document, at + 1), element(document, at + 2)]}


def test_inserted_paragraph_with_only_a_level_joins_the_list_before_it():
    document = agreement()
    apply(document, [{"op": "insert", "after": 5, "blocks": [{"text": "Term", "level": 1},
                                                              {"text": "Start", "level": 2}]}])
    assert shown(document) == ["Agreement", "1. Services", "1.1 Scope", "(a) first", "(b) second", "2. Term",
                               "2.1 Start", "3. Fees", "3.1 Amount", TABLE, "Closing"]


def test_a_level_alone_joins_the_list_before_the_place_not_one_after_it():
    document = agreement()
    apply(document, [{"op": "insert", "at": "end", "blocks": [{"text": "point", "list": "bullets"}]},
                     {"op": "set_cell", "n": 8, "row": 2, "col": 2, "blocks": [{"text": "dot", "list": "bullets"}]}])
    apply(document, [{"op": "insert", "after": 3, "blocks": [{"text": "x", "level": 3}]},
                     {"op": "insert", "before": 8, "blocks": [{"text": "y", "level": 1}]},
                     {"op": "insert", "after": 8, "blocks": [{"text": "z", "level": 1}]}])
    dot = {"text": "dot", "list": "bullets", "level": 1, "number": "•"}
    assert shown(document) == ["Agreement", "1. Services", "1.1 Scope", "(a) x", "(b) first", "(c) second", "2. Fees",
                               "2.1 Amount", "3. y", [["Item", "Fee"], ["Advice", [dot]]], "• z", "Closing",
                               "• point"]


def test_insert_end_is_before_the_section_properties():
    document = agreement()
    apply(document, [{"op": "insert", "at": "end", "blocks": [{"type": "page_break"}, {"type": "table",
                                                                                         "rows": [["x"]]}]}])
    body = document.element.body
    assert tags(body)[-3:] == ["p", "tbl", "sectPr"]
    assert shown(document)[-2:] == ["<page break>", [["x"]]]


def test_replace_text_keeps_style_list_level_and_number():
    document = agreement()
    report = apply(document, [{"op": "replace", "n": 3, "text": "The <b>extent</b>"},
                              {"op": "replace", "n": 1, "text": "Contract"}])
    assert items(document)[2] == {"n": 3, "text": "The <b>extent</b>", "list": "clauses", "level": 2,
                                  "number": "1.1"}
    assert items(document)[0] == {"n": 1, "text": "Contract", "style": "Title"}
    assert shown(document)[3:] == AGREEMENT[3:]
    assert report == {"elements": [element(document, 1), element(document, 3)]}


def test_replace_text_takes_the_first_runs_look():
    document = written([])
    p = para(document, run_xml("Small ", '<w:b/><w:sz w:val="16"/>') + run_xml("print", '<w:sz w:val="16"/>'))
    report = apply(document, [{"op": "replace", "n": 1, "text": "Fine <i>print</i>"}])
    assert items(document) == [{"n": 1, "text": "Fine <i>print</i>"}]
    assert [r.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) for r in p.findall(qn("w:r"))] == ["16", "16"]
    assert "dropped" not in report


def test_replace_with_a_block():
    document = agreement()
    report = apply(document, [{"op": "replace", "n": 9, "block": {"text": "The end", "align": "center"}},
                              {"op": "replace", "n": 5, "block": {"type": "table", "rows": [["a", "b"]]}},
                              {"op": "replace", "n": 1, "block": {"type": "page_break"}}])
    assert shown(document) == ["<page break>", "1. Services", "1.1 Scope", "(a) first", [["a", "b"]], "2. Fees",
                               "2.1 Amount", TABLE, "The end"]
    assert items(document)[8] == {"n": 9, "text": "The end", "align": "center"}
    assert report == {"elements": [element(document, n) for n in (1, 5, 9)]}


def test_delete_one_and_a_range():
    document = agreement()
    assert apply(document, [{"op": "delete", "n": 4}]) == {"elements": [], "deleted": 1}
    assert shown(document) == ["Agreement", "1. Services", "1.1 Scope", "(a) second", "2. Fees", "2.1 Amount",
                               TABLE, "Closing"]
    document = agreement()
    assert apply(document, [{"op": "delete", "n": 3, "to": 5}, {"op": "delete", "n": 8}]) == {
        "elements": [], "deleted": 4}
    assert shown(document) == ["Agreement", "1. Services", "2. Fees", "2.1 Amount", "Closing"]


def test_set_level_list_style_and_alignment():
    document = agreement()
    report = apply(document, [{"op": "set", "n": 5, "level": 2},
                              {"op": "set", "n": 6, "list": None},
                              {"op": "set", "n": 9, "style": "Heading 2", "align": "center", "keep_with_next": True,
                               "page_break_before": True}])
    assert shown(document) == ["Agreement", "1. Services", "1.1 Scope", "(a) first", "1.2 second", "Fees",
                               "1.3 Amount", TABLE, "Closing"]
    assert items(document)[8] == {"n": 9, "text": "Closing", "style": "Heading 2", "align": "center",
                                  "keep_with_next": True, "page_break_before": True}
    assert report == {"elements": [element(document, n) for n in (5, 6, 9)]}
    apply(document, [{"op": "set", "n": 9, "align": None, "keep_with_next": False, "page_break_before": False,
                      "style": "Normal"}])
    assert items(document)[8] == {"n": 9, "text": "Closing"}


def test_set_a_level_keeps_the_paragraphs_own_list():
    document = agreement()
    apply(document, [{"op": "insert", "after": 5, "blocks": [{"text": "point", "list": "bullets"}]}])
    assert shown(document)[5:7] == ["• point", "2. Fees"]
    apply(document, [{"op": "set", "n": 7, "level": 2}])
    assert shown(document)[5:8] == ["• point", "1.2 Fees", "1.3 Amount"]
    before = element(document, 5).pPr.numPr.numId.val
    apply(document, [{"op": "set", "n": 7, "level": 1}, {"op": "set", "n": 5, "level": 2}])
    assert element(document, 5).pPr.numPr.numId.val == before
    assert shown(document)[4:8] == ["1.2 second", "• point", "2. Fees", "2.1 Amount"]


def test_set_a_list_and_a_restart():
    document = agreement()
    apply(document, [{"op": "set", "n": 9, "list": "clauses", "level": 2},
                     {"op": "set", "n": 6, "restart": True}])
    assert shown(document) == ["Agreement", "1. Services", "1.1 Scope", "(a) first", "(b) second", "1. Fees",
                               "1.1 Amount", TABLE, "1.2 Closing"]
    assert items(document)[5]["restart"] is True
    apply(document, [{"op": "set", "n": 6, "restart": False}])
    assert shown(document)[5:7] == ["2. Fees", "2.1 Amount"]
    refused(document, [{"op": "set", "n": 1, "restart": True}], r"edit 1 \(set\).*item 1 is not in a list")
    refused(document, [{"op": "set", "n": 1, "level": 4, "list": "clauses"}], r"edit 1 \(set\).*no level 4")
    refused(document, [{"op": "set", "n": 5, "level": 4}], r"edit 1 \(set\).*no level 4")


def test_set_list_null_on_a_paragraph_its_style_numbers():
    document = docx.Document()
    for text in ("one", "two", "three"):
        document.add_paragraph(text, style="List Number")
    document = reopened(document)
    assert [item["number"] for item in items(document)] == ["1.", "2.", "3."]
    apply(document, [{"op": "set", "n": 2, "list": None}])
    assert [item.get("number") for item in items(document)] == ["1.", None, "2."]
    assert element(document, 2).pPr.numPr.numId.val == 0


def test_replace_text_once_and_everywhere():
    document = agreement()
    report = apply(document, [{"op": "replace_text", "find": "Amount", "with": "Sum due"}])
    assert shown(document)[6] == "2.1 Sum due"
    assert report == {"elements": [element(document, 7)],
                      "replace_text": [{"find": "Amount", "count": 1, "skipped": 0}]}
    report = apply(document, [{"op": "replace_text", "find": "Fee", "with": "Price", "all": True},
                              {"op": "replace_text", "find": "s", "with": "z", "n": 2, "all": True},
                              {"op": "replace_text", "find": "absent", "with": "x", "all": True}])
    assert shown(document) == ["Agreement", "1. Servicez", "1.1 Scope", "(a) first", "(b) second", "2. Prices",
                               "2.1 Sum due", [["Item", "Price"], ["Advice", "100"]], "Closing"]
    assert report == {"elements": [element(document, n) for n in (2, 6, 8)],
                      "replace_text": [{"find": "Fee", "count": 2, "skipped": 0},
                                       {"find": "s", "count": 1, "skipped": 0},
                                       {"find": "absent", "count": 0, "skipped": 0}]}


def test_replace_text_needs_exactly_one_match_unless_all():
    document = agreement()
    refused(document, [{"op": "replace_text", "find": "Fee", "with": "Price"}],
            r"edit 1 \(replace_text\).*'Fee' occurs 2 times.*give n, or all: true")
    document = agreement()
    refused(document, [{"op": "replace_text", "find": "fee", "with": "Price"}], r"'fee' was not found")
    document = agreement()
    refused(document, [{"op": "replace_text", "find": "Fee", "with": "Price", "n": 3}],
            r"'Fee' was not found in item 3")
    document = agreement()
    apply(document, [{"op": "replace_text", "find": "Fee", "with": "Price", "n": 8}])
    assert shown(document)[5:8] == ["2. Fees", "2.1 Amount", [["Item", "Price"], ["Advice", "100"]]]


def test_replace_text_sees_what_the_call_wrote_before_it():
    document = agreement()
    report = apply(document, [{"op": "insert", "at": "end", "blocks": [{"text": "Total due"}]},
                              {"op": "replace", "n": 9, "text": "All due"},
                              {"op": "replace_text", "find": "due", "with": "owed", "all": True}])
    assert shown(document)[8:] == ["All owed", "Total owed"]
    assert report["replace_text"] == [{"find": "due", "count": 2, "skipped": 0}]
    assert report["elements"] == [element(document, 9), element(document, 10)]


def test_replace_text_across_runs_of_different_formatting():
    document = written([{"text": "Dear <b>Fen</b>nick & Sons, <i>hello</i>"}])
    report = apply(document, [{"op": "replace_text", "find": "Fennick & Sons", "with": "Oakes"}])
    assert items(document) == [{"n": 1, "text": "Dear <b>Oakes</b>, <i>hello</i>"}]
    assert report["replace_text"] == [{"find": "Fennick & Sons", "count": 1, "skipped": 0}]


def test_replace_text_with_nothing_and_with_a_tab():
    document = written([{"text": "one <b>two</b> three"}])
    apply(document, [{"op": "replace_text", "find": "two", "with": ""},
                     {"op": "replace_text", "find": "one ", "with": "1\t"}])
    assert items(document) == [{"n": 1, "text": "1\t three"}]
    assert tags(element(document, 1)) == ["r", "r"]


def test_replace_text_skips_a_link_and_says_so():
    document = written([{"text": "Fennick writes."}])
    para(document, run_xml("See ") + f'<w:hyperlink w:anchor="top">{run_xml("Fennick")}</w:hyperlink>')
    link = etree.tostring(element(document, 2))
    report = apply(document, [{"op": "replace_text", "find": "Fennick", "with": "Oakes"}])
    assert shown(document) == ["Oakes writes.", "See Fennick"]
    assert report["replace_text"] == [{"find": "Fennick", "count": 1, "skipped": 1}]
    assert etree.tostring(element(document, 2)) == link
    refused(document, [{"op": "replace_text", "find": "Fennick", "with": "Oakes"}],
            r"'Fennick' was not found.*occurs 1 time inside a field, link or tracked change")


def test_replace_text_in_headers_only_when_asked():
    document = agreement()
    headers.set_text(document, "footer", "Fees agreement")
    headers.set_text(document, "header", "No Fees", "first")
    document = reopened(document)
    report = apply(document, [{"op": "replace_text", "find": "Fees", "with": "Costs", "all": True}])
    assert report["replace_text"] == [{"find": "Fees", "count": 1, "skipped": 0}]
    assert headers.read(document)["footer"]["other"] == "Fees agreement"
    report = apply(document, [{"op": "replace_text", "find": "Fees", "with": "Rates", "all": True,
                               "headers": True}])
    assert report == {"elements": [], "replace_text": [{"find": "Fees", "count": 3, "skipped": 0}]}
    assert headers.read(document) == {"header": {"first": "No Rates", "other": ""},
                                      "footer": {"first": "Rates agreement", "other": "Rates agreement"},
                                      "sections": 1}


def test_set_cell_text_and_blocks():
    document = agreement()
    table = element(document, 8)
    first = next(wml.table_cells(table))[0]
    first[-1].addnext(parse_xml(f"<w:p {W}>{run_xml('second line')}</w:p>"))
    kept = first.find(qn("w:p"))
    report = apply(document, [{"op": "set_cell", "n": 8, "row": 1, "col": 1, "text": "<b>Service</b>"},
                              {"op": "set_cell", "n": 8, "row": 2, "col": 2,
                               "blocks": [{"text": "EUR 100", "align": "right"}, {"text": "per hour"}]}])
    assert shown(document)[7] == [["<b>Service</b>", "Fee"],
                                  ["Advice", [{"text": "EUR 100", "align": "right"}, "per hour"]]]
    assert report == {"elements": [table]}
    assert first.findall(qn("w:p")) == [kept]


def test_set_cell_blocks_can_join_a_list():
    document = agreement()
    apply(document, [{"op": "set_cell", "n": 8, "row": 2, "col": 1, "blocks": [{"text": "in a cell", "level": 2}]}])
    assert shown(document)[7] == [["Item", "Fee"], [[{"text": "in a cell", "list": "clauses", "level": 2,
                                                       "number": "2.2"}], "100"]]


def test_set_header_and_footer():
    document = agreement()
    report = apply(document, [{"op": "set_header", "text": "<b>Draft</b>"},
                              {"op": "set_footer", "text": "Page <page/> of <pages/>", "pages": "all"}])
    assert report == {"elements": []}
    assert headers.read(document) == {"header": {"other": "<b>Draft</b>"},
                                      "footer": {"other": "Page <page/> of <pages/>"}, "sections": 1}
    document.sections[0].first_page_footer.paragraphs[0].add_run("Left over")
    report = apply(document, [{"op": "set_header", "text": "Cover", "pages": "first"}])
    assert report == {"elements": [], "dropped": [{"part": "footer.first", "what": ["unused text"]}]}
    para_xml = run_xml("See ") + f'<w:hyperlink w:anchor="top">{run_xml("the top")}</w:hyperlink>'
    document.sections[0].footer.paragraphs[0]._p.extend(parse_xml(f"<w:p {W}>{para_xml}</w:p>"))
    report = apply(document, [{"op": "set_footer", "text": "Plain", "pages": "other"},
                              {"op": "set_footer", "text": "Plainer", "pages": "other"}])
    assert report == {"elements": [], "dropped": [{"part": "footer.other", "what": ["link"]}]}


# ---------------------------------------------------------------- every n means the version read

def test_one_call_of_many_edits_lands_where_the_version_read_says():
    document = plain(9)
    report = apply(document, [
        {"op": "insert", "after": 2, "blocks": [{"text": "A"}]},
        {"op": "delete", "n": 2},
        {"op": "insert", "before": 3, "blocks": [{"text": "B"}]},
        {"op": "replace", "n": 5, "text": "five"},
        {"op": "delete", "n": 6, "to": 7},
        {"op": "insert", "at": "end", "blocks": [{"text": "Z"}]},
    ])
    assert shown(document) == ["P1", "A", "B", "P3", "P4", "five", "P8", "P9", "Z"]
    assert report == {"elements": [element(document, n) for n in (2, 3, 6, 9)], "deleted": 3}


def test_inserts_at_one_place_keep_the_order_of_the_call():
    document = plain(3)
    apply(document, [{"op": "insert", "after": 1, "blocks": [{"text": "X"}, {"text": "X2"}]},
                     {"op": "insert", "before": 3, "blocks": [{"text": "V"}]},
                     {"op": "insert", "after": 1, "blocks": [{"text": "Y"}]},
                     {"op": "insert", "before": 3, "blocks": [{"text": "W"}]},
                     {"op": "insert", "at": "start", "blocks": [{"text": "S"}]},
                     {"op": "insert", "before": 1, "blocks": [{"text": "T"}]},
                     {"op": "insert", "at": "end", "blocks": [{"text": "E"}]},
                     {"op": "insert", "after": 3, "blocks": [{"text": "F"}]},
                     {"op": "insert", "at": "end", "blocks": [{"text": "G"}]}])
    assert shown(document) == ["S", "T", "P1", "X", "X2", "Y", "P2", "V", "W", "P3", "F", "E", "G"]


def test_an_insert_next_to_an_item_the_call_removes_survives():
    document = plain(4)
    apply(document, [{"op": "insert", "after": 2, "blocks": [{"text": "after two"}]},
                     {"op": "insert", "before": 2, "blocks": [{"text": "before two"}]},
                     {"op": "insert", "after": 3, "blocks": [{"text": "after three"}]},
                     {"op": "delete", "n": 2},
                     {"op": "replace", "n": 3, "block": {"text": "three"}}])
    assert shown(document) == ["P1", "before two", "after two", "three", "after three", "P4"]


def test_step_three_runs_in_the_order_given_and_deletes_come_last():
    document = plain(3)
    report = apply(document, [{"op": "delete", "n": 3},
                              {"op": "replace_text", "find": "P", "with": "Q", "all": True},
                              {"op": "replace", "n": 1, "text": "P again"},
                              {"op": "replace_text", "find": "P", "with": "R", "n": 1},
                              {"op": "set", "n": 1, "align": "right"}])
    assert items(document) == [{"n": 1, "text": "R again", "align": "right"}, {"n": 2, "text": "Q2"}]
    assert report == {"elements": [element(document, 1), element(document, 2)], "deleted": 1,
                      "replace_text": [{"find": "P", "count": 3, "skipped": 0},
                                       {"find": "P", "count": 1, "skipped": 0}]}


def test_lists_given_with_the_call_serve_every_edit_of_it():
    document = plain(2)
    apply(document, [{"op": "insert", "at": "end", "blocks": [{"text": "a", "list": "steps"},
                                                              {"text": "b", "list": "steps"}]},
                     {"op": "set", "n": 1, "list": "steps"},
                     {"op": "replace", "n": 2, "block": {"text": "sub", "level": 2}}],
          lists={"steps": ["Step 1:", "(a)"]})
    assert shown(document) == ["Step 1: P1", "(a) sub", "Step 2: a", "Step 3: b"]


def test_a_document_without_items():
    document = written([])
    refused(document, [{"op": "delete", "n": 1}], r"there is no item 1; the version read has no items")
    apply(document, [{"op": "insert", "at": "start", "blocks": [{"text": "first"}]},
                     {"op": "insert", "at": "end", "blocks": [{"text": "last"}]}])
    assert shown(document) == ["first", "last"]
    assert tags(document.element.body) == ["p", "p", "sectPr"]


def test_items_inside_a_content_control_are_items_like_any_other():
    document = plain(1)
    sdt = parse_xml(f"<w:sdt {W}><w:sdtContent><w:p>{run_xml('C1')}</w:p><w:p>{run_xml('C2')}</w:p>"
                    "</w:sdtContent></w:sdt>")
    element(document, 1).addnext(sdt)
    para(document, run_xml("P4"))
    assert shown(document) == ["P1", "C1", "C2", "P4"]
    apply(document, [{"op": "insert", "after": 3, "blocks": [{"text": "after C2"}]},
                     {"op": "delete", "n": 2},
                     {"op": "replace", "n": 3, "block": {"text": "c2"}},
                     {"op": "insert", "before": 2, "blocks": [{"text": "before C1"}]}])
    assert shown(document) == ["P1", "before C1", "c2", "after C2", "P4"]
    assert tags(sdt[0]) == ["p", "p", "p"]
    apply(document, [{"op": "delete", "n": 2, "to": 4}])
    assert shown(document) == ["P1", "P4"]


def test_an_item_the_call_removes_is_named_by_no_other_edit():
    removals = ({"op": "delete", "n": 2, "to": 4}, {"op": "replace", "n": 3, "block": {"text": "x"}})
    others = ({"op": "replace", "n": 3, "text": "x"}, {"op": "set", "n": 3, "align": "left"},
              {"op": "replace_text", "find": "P", "with": "Q", "n": 3}, {"op": "delete", "n": 3},
              {"op": "delete", "n": 1, "to": 3}, {"op": "replace", "n": 3, "block": {"text": "y"}})
    for removal in removals:
        for other in others:
            for pair in ([removal, other], [other, removal]):
                refused(plain(5), pair, r"edit [12] \(\w+\): item \d is removed by edit [12] \(\w+\) of the same call")
    refused(plain(5), [{"op": "replace", "n": 2, "text": "x"}, {"op": "replace", "n": 2, "text": "y"}],
            r"edit 2 \(replace\): item 2 already gets a new text from edit 1")
    document = agreement()
    refused(document, [{"op": "delete", "n": 8}, {"op": "set_cell", "n": 8, "row": 1, "col": 1, "text": ""}],
            r"edit 2 \(set_cell\): item 8 is removed by edit 1 \(delete\)")


# ---------------------------------------------------------------- refused before anything changes

def with_section_break():
    document = plain(3)
    document.add_section()
    document = reopened(document)
    assert [item.get("section_break") for item in items(document)] == [None, None, None, True]
    return document


BAD = [
    ([{"op": "delete", "n": 99}], r"edit 2 \(delete\): there is no item 99.*items 1 to 9"),
    ([{"op": "replace", "n": 0, "text": "x"}], r"edit 2 \(replace\): there is no item 0"),
    ([{"op": "set", "n": True, "align": "left"}], r"edit 2 \(set\): there is no item True"),
    ([{"op": "delete", "n": 4, "to": 10}], r"edit 2 \(delete\): there is no item 10"),
    ([{"op": "delete", "n": 4, "to": 3}], r"edit 2 \(delete\).*'to'"),
    ([{"op": "insert", "after": 10, "blocks": [{"text": "x"}]}], r"edit 2 \(insert\): there is no item 10"),
    ([{"op": "move", "n": 1}], r"edit 2: the op 'move' is not known"),
    ([{"n": 1}], r"edit 2: .*op"),
    (["delete 3"], r"edit 2: an edit is an object"),
    ([{"op": "delete", "n": 1, "too": 2}], r"edit 2 \(delete\): the key 'too' is not known"),
    ([{"op": "delete"}], r"edit 2 \(delete\): the key 'n' is missing"),
    ([{"op": "set", "n": 2, "bold": True}], r"edit 2 \(set\): the key 'bold' is not known"),
    ([{"op": "set", "n": 2}], r"edit 2 \(set\)"),
    ([{"op": "set", "n": 2, "style": "Nope"}], r"edit 2 \(set\): field \"style\": the document has no paragraph"),
    ([{"op": "set", "n": 2, "list": None, "level": 2}], r"edit 2 \(set\)"),
    ([{"op": "set", "n": 2, "restart": "yes"}], r"edit 2 \(set\)"),
    ([{"op": "set", "n": 2, "level": 0}], r"edit 2 \(set\): field \"level\""),
    ([{"op": "set", "n": 8, "align": "left"}], r"edit 2 \(set\): item 8 is a table"),
    ([{"op": "insert", "at": "end", "blocks": [{"text": "x"}, {"text": "y", "style": "Nope"}]}],
     r"edit 2 \(insert\): block 2: field \"style\": the document has no paragraph style 'Nope'"),
    ([{"op": "insert", "at": "end", "blocks": []}], r"edit 2 \(insert\).*blocks"),
    ([{"op": "insert", "at": "middle", "blocks": [{}]}], r"edit 2 \(insert\).*'at'"),
    ([{"op": "insert", "after": 1, "before": 2, "blocks": [{}]}], r"edit 2 \(insert\).*one of"),
    ([{"op": "insert", "blocks": [{}]}], r"edit 2 \(insert\).*one of"),
    ([{"op": "insert", "at": "end", "blocks": [{"text": "a\nb"}]}], r"edit 2 \(insert\): block 1.*newline"),
    ([{"op": "replace", "n": 3, "block": {"text": "x", "style": "Nope"}}],
     r"edit 2 \(replace\): field \"style\": the document has no paragraph style 'Nope'"),
    ([{"op": "replace", "n": 3, "text": "x", "block": {}}], r"edit 2 \(replace\).*one of"),
    ([{"op": "replace", "n": 3}], r"edit 2 \(replace\).*one of"),
    ([{"op": "replace", "n": 3, "text": "<b>open"}], r"edit 2 \(replace\).*never closes"),
    ([{"op": "replace", "n": 3, "text": 5}], r"edit 2 \(replace\)"),
    ([{"op": "replace", "n": 8, "text": "x"}],
     r"edit 2 \(replace\): item 8 is a table; use set_cell, or replace with a block"),
    ([{"op": "delete", "n": 3}, {"op": "set", "n": 3, "align": "left"}],
     r"edit 3 \(set\): item 3 is removed by edit 2 \(delete\)"),
    ([{"op": "delete", "n": 3, "to": 5}, {"op": "delete", "n": 5, "to": 6}],
     r"edit 3 \(delete\): item 5 is removed by edit 2 \(delete\)"),
    ([{"op": "replace_text", "find": "", "with": "x"}], r"edit 2 \(replace_text\).*'find'"),
    ([{"op": "replace_text", "find": "Fee"}], r"edit 2 \(replace_text\): the key 'with' is missing"),
    ([{"op": "replace_text", "find": "Fee", "with": "a\nb"}], r"edit 2 \(replace_text\).*newline"),
    ([{"op": "replace_text", "find": "Fee", "with": "x", "n": 6, "headers": True}],
     r"edit 2 \(replace_text\).*headers"),
    ([{"op": "replace_text", "find": "Fee", "with": "x", "all": "yes"}], r"edit 2 \(replace_text\).*'all'"),
    ([{"op": "set_cell", "n": 3, "row": 1, "col": 1, "text": "x"}], r"edit 2 \(set_cell\): item 3 is not a table"),
    ([{"op": "set_cell", "n": 8, "row": 3, "col": 1, "text": "x"}], r"edit 2 \(set_cell\).*row 3"),
    ([{"op": "set_cell", "n": 8, "row": 1, "col": 0, "text": "x"}], r"edit 2 \(set_cell\).*cell 0"),
    ([{"op": "set_cell", "n": 8, "row": 1, "col": 1}], r"edit 2 \(set_cell\).*one of"),
    ([{"op": "set_cell", "n": 8, "row": 1, "col": 1, "blocks": [{"type": "page_break"}]}],
     r"edit 2 \(set_cell\).*paragraph"),
    ([{"op": "set_cell", "n": 8, "row": 1, "col": 1, "blocks": []}], r"edit 2 \(set_cell\).*blocks"),
    ([{"op": "set_header", "text": "x", "pages": "odd"}], r"edit 2 \(set_header\).*'pages'"),
    ([{"op": "set_footer", "text": "<i>x"}], r"edit 2 \(set_footer\).*never closes"),
    ([{"op": "set_footer"}], r"edit 2 \(set_footer\): the key 'text' is missing"),
]


@pytest.mark.parametrize("bad, match", BAD, ids=[str(k) for k in range(len(BAD))])
def test_a_refusal_of_the_check_leaves_the_document_as_it_was(bad, match):
    document = agreement()
    numbering_root = document.part.part_related_by(RT.NUMBERING).element
    before = etree.tostring(document.element), etree.tostring(numbering_root)
    good = {"op": "insert", "at": "start", "blocks": [{"text": "x", "list": "steps"}]}
    refused(document, [good, *bad], match, lists={"steps": ["Step 1"]})
    assert (etree.tostring(document.element), etree.tostring(numbering_root)) == before


def test_removing_a_section_break_is_refused_and_a_new_text_keeps_it():
    document = with_section_break()
    before = etree.tostring(document.element)
    for bad in ({"op": "delete", "n": 4}, {"op": "delete", "n": 2, "to": 4},
                {"op": "replace", "n": 4, "block": {"text": "x"}}):
        refused(document, [{"op": "insert", "at": "start", "blocks": [{}]}, bad],
                r"edit 2 \(\w+\): item 4 ends a section of the document; this plugin does not remove section")
    assert etree.tostring(document.element) == before
    apply(document, [{"op": "replace", "n": 4, "text": "Part two"},
                     {"op": "replace_text", "find": "two", "with": "2"},
                     {"op": "set", "n": 4, "align": "center"}])
    assert items(document)[3] == {"n": 4, "text": "Part 2", "align": "center", "section_break": True}
    assert len(document.sections) == 2


def test_other_calls_that_are_refused_whole():
    document = agreement()
    before = etree.tostring(document.element)
    for not_edits in (None, {}, [], "delete 3"):
        refused(document, not_edits, r"edits must be a list")
    refused(document, [{"op": "delete", "n": 1}], r"author", track={"author": ""})
    assert etree.tostring(document.element) == before
    page_break = written([{"type": "page_break"}, {"text": "x"}])
    refused(page_break, [{"op": "replace", "n": 1, "text": "x"}], r"item 1 is a page break")
    refused(page_break, [{"op": "set", "n": 1, "align": "left"}], r"item 1 is a page break")


def test_a_refusal_while_applying_names_its_edit():
    refused(plain(2), [{"op": "insert", "at": "end", "blocks": [{"text": "x"}]},
                       {"op": "insert", "after": 1, "blocks": [{"text": "y", "level": 2}]}],
            r"edit 2 \(insert\): block 1: field \"level\": there is no numbered paragraph before")
    refused(plain(2), [{"op": "insert", "at": "end", "blocks": [{"text": "y", "list": "nope"}]}],
            r"edit 1 \(insert\): block 1: field \"list\": there is no list 'nope'")
    refused(plain(2), [{"op": "set", "n": 2, "level": 2}], r"edit 1 \(set\): field \"level\": there is no numbered")
    refused(plain(2), [{"op": "set_header", "text": "x", "pages": "even"}], r"edit 1 \(set_header\): .*even pages")


def test_a_cell_joined_to_the_one_above_is_not_written():
    document = docx.Document()
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(1, 0))
    document = reopened(document)
    assert items(document)[0]["rows"][1][0] == {"joined_above": True}
    refused(document, [{"op": "set_cell", "n": 1, "row": 2, "col": 1, "text": "lost"}],
            r"edit 1 \(set_cell\).*joined to the cell above")
    apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 1, "text": "seen"}])
    assert items(document)[0]["rows"][0][0] == "seen"


# ---------------------------------------------------------------- two tables that touch

def test_a_new_table_next_to_a_table_is_refused():
    one = {"type": "table", "rows": [["x"]]}
    for bad, where in (([{"op": "insert", "after": 8, "blocks": [one]}], "after item 8"),
                       ([{"op": "insert", "before": 8, "blocks": [{"text": "p"}, one]}], "before item 8"),
                       ([{"op": "replace", "n": 9, "block": one}], "after item 8"),
                       ([{"op": "replace", "n": 7, "block": one}], "before item 8"),
                       ([{"op": "insert", "after": 2, "blocks": [one]},
                         {"op": "insert", "before": 3, "blocks": [one]}], "after item 2"),
                       ([{"op": "insert", "after": 6, "blocks": [one]}, {"op": "delete", "n": 7}],
                        "before item 8")):
        refused(agreement(), bad, rf"table would directly follow a table \({where}\) and Word would join them")
    document = agreement()
    apply(document, [{"op": "insert", "after": 8, "blocks": [{}, one]},
                     {"op": "insert", "before": 8, "blocks": [one, {"type": "page_break"}]}])
    assert shown(document)[6:] == ["2.1 Amount", [["x"]], "<page break>", TABLE, "", [["x"]], "Closing"]


# ---------------------------------------------------------------- what the call did not name is as it was

def frozen(document) -> list:
    return [(el, etree.tostring(el)) for el in reading.item_elements(document)]


def assert_untouched(before: list, named: set) -> None:
    for n, (el, xml) in enumerate(before, 1):
        if n not in named:
            assert etree.tostring(el) == xml, f"item {n} changed"
            assert el.getparent() is not None, f"item {n} is gone"


@pytest.mark.parametrize("edit_list, named", [
    ([{"op": "insert", "after": 3, "blocks": [{"text": "x", "level": 3}, {"type": "table", "rows": [["a"]]}]}], set()),
    ([{"op": "insert", "at": "start", "blocks": [{"text": "x", "list": "clauses"}]}], set()),
    ([{"op": "replace", "n": 3, "text": "<u>x</u>"}], {3}),
    ([{"op": "replace", "n": 5, "block": {"text": "x", "list": "clauses", "restart": True}}], {5}),
    ([{"op": "delete", "n": 4, "to": 5}], {4, 5}),
    ([{"op": "set", "n": 6, "level": 2, "align": "right", "style": "Heading 1"}], {6}),
    ([{"op": "set", "n": 6, "list": None}], {6}),
    ([{"op": "replace_text", "find": "Amount", "with": "Sum", "n": 7}], {7}),
    ([{"op": "replace_text", "find": "Fee", "with": "Price", "all": True}], {6, 8}),
    ([{"op": "set_cell", "n": 8, "row": 2, "col": 2, "text": "x"}], {8}),
    ([{"op": "set_cell", "n": 8, "row": 1, "col": 1, "blocks": [{"text": "x", "list": "bullets"}]}], {8}),
    ([{"op": "set_header", "text": "x"}], set()),
    ([{"op": "set_footer", "text": "x", "pages": "first"}], set()),
])
def test_items_the_call_does_not_name_stay_as_they_were(edit_list, named):
    document = agreement()
    before = frozen(document)
    apply(document, edit_list)
    assert_untouched(before, named)


def test_only_the_cell_named_changes():
    document = agreement()
    cells = [cell for row in wml.table_cells(element(document, 8)) for cell in row]
    before = [etree.tostring(cell) for cell in cells]
    apply(document, [{"op": "set_cell", "n": 8, "row": 2, "col": 1, "text": "x"}])
    after = [etree.tostring(cell) for cell in cells]
    assert [k for k in range(4) if before[k] != after[k]] == [2]


# ---------------------------------------------------------------- comments and bookmarks are never removed

def anchors(el) -> list[str]:
    """The anchors and runs in ``el``, in order: ``start 0``, ``end 0``, ``reference 0``, ``run``."""
    out = []
    for child in el.iter(qn("w:commentRangeStart"), qn("w:commentRangeEnd"), qn("w:bookmarkStart"),
                         qn("w:bookmarkEnd"), qn("w:r")):
        name = etree.QName(child).localname
        if name == "r":
            reference = child.find(qn("w:commentReference"))
            out.append("run" if reference is None else f'reference {reference.get(qn("w:id"))}')
        else:
            out.append(f'{name.replace("comment", "").replace("Range", "").lower()} {child.get(qn("w:id"))}')
    return out


def comments_of(document) -> int:
    return len(list(reopened(document).comments))


def test_a_comment_on_a_replaced_paragraph_stays_anchored():
    document = written([{"text": "Before"}, {"text": "The fee is <b>high</b>.", "style": "Title"}])
    comment_on(document, document.paragraphs[1].runs[1])
    p = element(document, 2)
    assert anchors(p) == ["run", "start 0", "run", "end 0", "reference 0", "run"]
    report = apply(document, [{"op": "replace", "n": 2, "text": "The fee is <b>low</b> now."}])
    assert tags(p) == ["pPr", "commentRangeStart", "r", "r", "r", "commentRangeEnd", "r"]
    assert anchors(p) == ["start 0", "run", "run", "run", "end 0", "reference 0"]
    assert report == {"elements": [p], "touched_marks": [{"n": 2, "what": ["comment"]}]}
    assert items(document)[1] == {"n": 2, "text": "The fee is <b>low</b> now.", "style": "Title", "has": ["comment"]}
    assert comments_of(document) == 1


def test_delete_the_paragraph_a_comment_starts_in():
    document = plain(4)
    comment_on(document, document.paragraphs[1].runs[0], document.paragraphs[2].runs[0])
    a, b = element(document, 2), element(document, 3)
    assert (anchors(a), anchors(b)) == (["start 0", "run"], ["run", "end 0", "reference 0"])
    before = frozen(document)
    report = apply(document, [{"op": "delete", "n": 2}])
    assert anchors(b) == ["start 0", "run", "end 0", "reference 0"]
    assert report == {"elements": [], "deleted": 1, "anchors_moved": 1,
                      "touched_marks": [{"n": 2, "what": ["comment"]}]}
    assert_untouched(before, {2, 3})
    assert comments_of(document) == 1


def test_delete_the_last_items_with_a_comment():
    document = plain(4)
    comment_on(document, document.paragraphs[2].runs[0], document.paragraphs[3].runs[0])
    document.paragraphs[1].paragraph_format.keep_with_next = True
    report = apply(document, [{"op": "delete", "n": 3, "to": 4}])
    assert shown(document) == ["P1", "P2"]
    last = element(document, 2)
    assert tags(last) == ["pPr", "commentRangeStart", "r", "commentRangeEnd", "r"]
    assert anchors(last) == ["start 0", "run", "end 0", "reference 0"]
    assert report == {"elements": [], "deleted": 2, "anchors_moved": 3,
                      "touched_marks": [{"n": 3, "what": ["comment"]}, {"n": 4, "what": ["comment"]}]}
    assert comments_of(document) == 1


def test_bookmarks_around_replaced_text_survive_in_their_order():
    document = written([])
    one = para(document, run_xml("a ") + '<w:bookmarkStart w:id="1" w:name="clause"/>' + run_xml("b")
               + '<w:bookmarkEnd w:id="1"/>' + run_xml(" c"))
    two = para(document, '<w:bookmarkStart w:id="2" w:name="first"/>' + run_xml("a") + '<w:bookmarkEnd w:id="2"/>'
               '<w:bookmarkStart w:id="3" w:name="second"/>' + run_xml("b") + '<w:bookmarkEnd w:id="3"/>')
    report = apply(document, [{"op": "replace", "n": 1, "text": "x"}, {"op": "replace", "n": 2, "text": "<b>y</b> z"}])
    assert anchors(one) == ["bookmarkstart 1", "run", "bookmarkend 1"]
    assert anchors(two) == ["bookmarkstart 2", "bookmarkstart 3", "run", "run", "bookmarkend 2", "bookmarkend 3"]
    assert report == {"elements": [one, two]}
    assert one.find(qn("w:bookmarkStart")).get(qn("w:name")) == "clause"


def test_a_reference_run_that_also_holds_text_is_split():
    document = written([{"text": "The fee"}])
    comment_on(document, document.paragraphs[0].runs[0])
    p = element(document, 1)
    reference = p[-1]
    reference.insert(1, parse_xml(f'<w:t {W}>note</w:t>'))
    reference.find(qn("w:rPr")).append(parse_xml(f"<w:i {W}/>"))
    assert items(document) == [{"n": 1, "text": "The fee<i>note</i>", "has": ["comment", "formatting"]}]
    report = apply(document, [{"op": "replace", "n": 1, "text": "The price"}])
    assert anchors(p) == ["start 0", "run", "end 0", "reference 0"]
    assert tags(p[-1]) == ["rPr", "commentReference"]
    assert p[-1].find(qn("w:rPr")).find(qn("w:i")) is not None
    assert items(document) == [{"n": 1, "text": "The price", "has": ["comment"]}]
    assert report["dropped"] == [{"n": 1, "what": ["formatting"]}]
    assert comments_of(document) == 1


def test_delete_next_to_a_table_moves_anchors_into_its_first_cell():
    document = written([{"text": "Lead"}, {"type": "table", "rows": [["Item", "Fee"]]}, {"text": "After"}])
    lead = element(document, 1)
    lead.insert(0, parse_xml(f'<w:bookmarkStart {W} w:id="5" w:name="lead"/>'))
    lead.append(parse_xml(f'<w:bookmarkEnd {W} w:id="5"/>'))
    report = apply(document, [{"op": "delete", "n": 1}])
    cells = next(wml.table_cells(element(document, 1)))
    assert tags(cells[0].find(qn("w:p"))) == ["bookmarkStart", "r", "bookmarkEnd"]
    assert anchors(cells[1]) == ["run"]
    assert report == {"elements": [], "deleted": 1, "anchors_moved": 2}


def test_delete_everything_leaves_one_paragraph_that_carries_the_anchors():
    document = plain(2)
    comment_on(document, document.paragraphs[0].runs[0])
    report = apply(document, [{"op": "delete", "n": 1, "to": 2}])
    assert items(document) == [{"n": 1, "text": "", "has": ["comment"]}]
    assert anchors(element(document, 1)) == ["start 0", "end 0", "reference 0"]
    assert report == {"elements": [], "deleted": 2, "anchors_moved": 3,
                      "touched_marks": [{"n": 1, "what": ["comment"]}]}
    assert comments_of(document) == 1
    document = plain(3)
    apply(document, [{"op": "delete", "n": 1}, {"op": "delete", "n": 2, "to": 3}])
    assert items(document) == [{"n": 1, "text": ""}]
    assert tags(document.element.body) == ["p", "sectPr"]


def test_moved_starts_go_after_the_starts_already_there_and_ends_to_the_end():
    document = written([])
    para(document, '<w:bookmarkStart w:id="1" w:name="a"/>' + run_xml("gone") + '<w:bookmarkEnd w:id="1"/>')
    para(document, '<w:bookmarkStart w:id="2" w:name="b"/>' + run_xml("gone too"))
    stays = para(document, '<w:pPr><w:jc w:val="center"/></w:pPr><w:bookmarkStart w:id="3" w:name="c"/>'
                 + run_xml("stays") + '<w:bookmarkEnd w:id="3"/><w:bookmarkEnd w:id="2"/>')
    report = apply(document, [{"op": "delete", "n": 1, "to": 2}])
    assert tags(stays)[0] == "pPr"
    assert anchors(stays) == ["bookmarkstart 3", "bookmarkstart 1", "bookmarkstart 2", "run", "bookmarkend 3",
                              "bookmarkend 2", "bookmarkend 1"]
    assert report == {"elements": [], "deleted": 2, "anchors_moved": 3}


def test_anchors_of_a_deleted_item_skip_the_items_deleted_with_it():
    document = plain(5)
    comment_on(document, document.paragraphs[1].runs[0])
    new = {"op": "insert", "after": 3, "blocks": [{"text": "new"}]}
    report = apply(document, [{"op": "delete", "n": 2}, new, {"op": "delete", "n": 3}])
    assert shown(document) == ["P1", "new", "P4", "P5"]
    assert anchors(element(document, 2)) == ["start 0", "run", "end 0", "reference 0"]
    assert report["anchors_moved"] == 3


def test_replace_with_a_block_moves_the_anchors_into_it():
    document = plain(3)
    comment_on(document, document.paragraphs[0].runs[0])
    comment_on(document, document.paragraphs[1].runs[0])
    report = apply(document, [{"op": "replace", "n": 1, "block": {"text": "<b>One</b>", "style": "Title"}},
                              {"op": "replace", "n": 2, "block": {"type": "table", "rows": [["a", "b"], ["c", "d"]]}}])
    assert tags(element(document, 1)) == ["pPr", "commentRangeStart", "r", "commentRangeEnd", "r"]
    cells = [cell for row in wml.table_cells(element(document, 2)) for cell in row]
    assert [anchors(cell) for cell in cells] == [["start 1", "run", "end 1", "reference 1"], ["run"], ["run"],
                                                 ["run"]]
    assert report == {"elements": [element(document, 1), element(document, 2)], "anchors_moved": 6,
                      "touched_marks": [{"n": 1, "what": ["comment"]}, {"n": 2, "what": ["comment"]}]}
    assert comments_of(document) == 2


def test_set_cell_moves_the_anchors_into_the_cells_first_paragraph():
    for new in ({"text": "x"}, {"blocks": [{"text": "x"}, {"text": "y"}]}):
        document = written([{"type": "table", "rows": [[["one", "two"], "other"]]}])
        cell = next(wml.table_cells(element(document, 1)))[0]
        comment_on(document, Paragraph(cell.findall(qn("w:p"))[1], None).runs[0])
        report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 1, **new}])
        first = cell.find(qn("w:p"))
        assert anchors(first) == ["start 0", "run", "end 0", "reference 0"]
        assert len(cell.findall(qn("w:p"))) == len(new.get("blocks", "x"))
        assert report == {"elements": [element(document, 1)], "anchors_moved": 3,
                          "touched_marks": [{"n": 1, "what": ["comment"]}]}
        assert comments_of(document) == 1


# ---------------------------------------------------------------- nothing is lost silently

LINK = run_xml("See ") + f'<w:hyperlink w:anchor="top">{run_xml("the top")}</w:hyperlink>'
DATED = run_xml("Dated ") + field_xml("DATE", "25 December 2026")
CHANGED = (run_xml("Notice of ") + f'<w:ins w:id="101" {BY}>{run_xml("sixty")}</w:ins>'
           + f'<w:del w:id="102" {BY}><w:r><w:delText>thirty</w:delText></w:r></w:del>' + run_xml(" days."))
FONTS = (run_xml("Arial ", '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>')
         + run_xml("Georgia", '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'))
BROKEN = run_xml("Before") + '<w:r><w:br w:type="page"/></w:r>' + run_xml("After")
HOLDING = {"link": LINK, "field": DATED, "change": CHANGED, "formatting": FONTS, "page_break": BROKEN}


def holding():
    document = written([{"text": "plain"}])
    for inner in HOLDING.values():
        para(document, inner)
    assert [item.get("has") for item in items(document)] == [None, *([kind] for kind in HOLDING)]
    return document


def test_replace_reports_what_the_old_text_held():
    document = holding()
    report = apply(document, [{"op": "replace", "n": n, "text": f"new {n}"} for n in range(1, 7)])
    assert items(document) == [{"n": n, "text": f"new {n}"} for n in range(1, 7)]
    assert report["dropped"] == [{"n": n, "what": [kind]} for n, kind in enumerate(HOLDING, 2)]
    assert report["touched_marks"] == [{"n": 4, "what": ["change"]}]
    fonts = element(document, 5).find(qn("w:r")).find(qn("w:rPr")).find(qn("w:rFonts"))
    assert fonts.get(qn("w:ascii")) == "Arial"


def test_a_text_read_and_written_back_drops_nothing_it_did_not_announce():
    document = written([{"text": "Page <page/> of <pages/>, <b>bold</b> <i>and <u>more</u></i>\t<mark>x</mark><br/>y"}])
    text = items(document)[0]["text"]
    report = apply(document, [{"op": "replace", "n": 1, "text": text}])
    assert report == {"elements": [element(document, 1)]}
    assert items(document) == [{"n": 1, "text": text}]


def test_delete_and_replace_with_a_block_report_what_was_held():
    document = holding()
    report = apply(document, [{"op": "insert", "at": "start", "blocks": [{"text": "new"}, {"text": "newer"}]},
                              {"op": "delete", "n": 2, "to": 4}, {"op": "replace", "n": 5, "block": {"text": "x"}},
                              {"op": "replace", "n": 6, "block": {"type": "page_break"}}])
    assert shown(document) == ["new", "newer", "plain", "x", "<page break>"]
    assert report["dropped"] == [{"n": 2, "what": ["link"]}, {"n": 3, "what": ["field"]},
                                 {"n": 4, "what": ["change"]}, {"n": 5, "what": ["formatting"]}]
    assert report["touched_marks"] == [{"n": 4, "what": ["change"]}]
    assert report["deleted"] == 3


def test_a_page_break_item_holds_nothing_more_than_its_page_break():
    document = written([{"type": "page_break"}, {"text": "x"}, {"type": "page_break"}, {"type": "page_break"}])
    report = apply(document, [{"op": "delete", "n": 1}, {"op": "replace", "n": 3, "block": {"text": "y"}},
                              {"op": "replace", "n": 4, "block": {"type": "table", "rows": [["z"]]}}])
    assert shown(document) == ["x", "y", [["z"]]]
    assert report == {"elements": [element(document, 2), element(document, 3)], "deleted": 1}


def test_delete_a_table_that_holds_a_comment():
    document = written([{"type": "table", "rows": [["Item", "Fee"], ["Advice", "100"]]}, {"text": "After"}])
    cells = [cell for row in wml.table_cells(element(document, 1)) for cell in row]
    comment_on(document, Paragraph(cells[3].find(qn("w:p")), None).runs[0])
    cells[1].find(qn("w:p")).append(parse_xml(f'<w:hyperlink {W} w:anchor="top">{run_xml("x")}</w:hyperlink>'))
    assert items(document)[0]["has"] == ["link", "comment"]
    report = apply(document, [{"op": "delete", "n": 1}])
    assert report == {"elements": [], "deleted": 1, "anchors_moved": 3,
                      "dropped": [{"n": 1, "what": ["link"]}], "touched_marks": [{"n": 1, "what": ["comment"]}]}
    assert anchors(element(document, 1)) == ["start 0", "run", "end 0", "reference 0"]
    assert comments_of(document) == 1


def test_set_cell_reports_what_the_cell_held():
    document = written([{"type": "table", "rows": [["Item", "Fee"]]}])
    cell = next(wml.table_cells(element(document, 1)))[1]
    cell.append(parse_xml(f"<w:p {W}>{LINK}</w:p>"))
    cell.append(parse_xml(f"<w:p {W}>{CHANGED}</w:p>"))
    report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 2, "text": "x"},
                              {"op": "set_cell", "n": 1, "row": 1, "col": 1, "text": "y"}])
    assert report == {"elements": [element(document, 1)], "dropped": [{"n": 1, "what": ["link", "change"]}],
                      "touched_marks": [{"n": 1, "what": ["change"]}]}
    assert items(document) == [{"n": 1, "type": "table", "rows": [["y", "x"]]}]


def test_replace_text_names_the_marked_items_it_wrote_in():
    document = written([{"text": "Notice"}])
    para(document, CHANGED)
    report = apply(document, [{"op": "insert", "at": "start", "blocks": [{"text": "A notice"}]},
                              {"op": "replace_text", "find": "Notice", "with": "Warning", "all": True}])
    assert shown(document) == ["A notice", "Warning", "Warning of sixty days."]
    assert report["touched_marks"] == [{"n": 2, "what": ["change"]}]
    assert "dropped" not in report


def ids_of(document) -> list[str]:
    return [el.get(qn("w:id")) for el in document.element.iter() if el.get(qn("w:id")) is not None]


def test_splitting_a_run_with_a_tracked_change_of_its_look_keeps_the_change_on_every_piece():
    document = written([{"text": "plain"}])
    change = f'<w:b/><w:rPrChange w:id="7" {BY}><w:rPr/></w:rPrChange>'
    p = para(document, '<w:bookmarkStart w:id="8" w:name="here"/>' + run_xml("one two three two", change)
             + '<w:bookmarkEnd w:id="8"/>')
    report = apply(document, [{"op": "replace_text", "find": "two", "with": "2", "all": True}])
    runs = p.findall(qn("w:r"))
    assert [r.find(qn("w:t")).text for r in runs] == ["one ", "2", " three ", "2"]
    assert all(len(r.findall(f'{qn("w:rPr")}/{qn("w:rPrChange")}')) == 1 for r in runs)
    assert all(r.find(qn("w:rPr")).find(qn("w:b")) is not None for r in runs)
    changes = [el.get(qn("w:id")) for el in document.element.iter(qn("w:rPrChange"))]
    assert sorted(changes, key=int) == ["7", "9", "10", "11"]
    assert sorted(ids_of(document), key=int) == ["7", "8", "8", "9", "10", "11"]      # 8: the bookmark's two ends
    assert report["touched_marks"] == [{"n": 2, "what": ["change"]}]


# ---------------------------------------------------------------- find_matches, skipped_matches, isolate

def paragraph(inner: str):
    return parse_xml(f"<w:p {W}>{inner}</w:p>")


def texts(runs) -> list[str]:
    return ["".join(t.text for t in r.findall(qn("w:t"))) for r in runs]


def test_matches_are_found_left_to_right_without_overlap():
    p = paragraph(run_xml("aaaa a") + run_xml("a"))
    assert len(edits.find_matches(p, "aa")) == 3
    assert edits.skipped_matches(p, "aa") == 0
    assert edits.find_matches(p, "b") == []
    before = etree.tostring(p)
    edits.find_matches(p, "aa")
    assert etree.tostring(p) == before


@pytest.mark.parametrize("note", ["<!--note-->", "<?pi note?>"])
def test_a_note_in_the_file_inside_a_text_does_not_cut_the_text(note):
    # an XML comment or processing instruction inside a w:t says nothing: the reading joins the text around it
    p = paragraph(f'<w:r><w:t xml:space="preserve">The fee{note} is due{note} now</w:t></w:r>')
    assert inline.to_text(inline.read(p)[0]) == "The fee is due now"
    (match,) = edits.find_matches(p, "fee is")
    assert texts(edits.isolate(match)) == ["fee is"]
    assert texts(p.findall(qn("w:r"))) == ["The ", "fee is", " due now"]
    assert inline.to_text(inline.read(p)[0]) == "The fee is due now"


def test_what_a_conflict_revision_takes_out_is_not_text():
    mine = f'<w14:conflictDel w:id="2" w:author="Clara">{run_xml("alpha")}</w14:conflictDel>'
    p = parse_xml(f'<w:p {nsdecls("w", "w14")}>{mine}{run_xml("beta alpha")}</w:p>')
    assert inline.to_text(inline.read(p)[0]) == "beta alpha"
    assert len(edits.find_matches(p, "alpha")) == 1 and edits.skipped_matches(p, "alpha") == 0


def test_isolate_splits_the_runs_at_both_ends_of_a_match():
    p = paragraph('<w:pPr><w:jc w:val="center"/></w:pPr>' + run_xml("The fee ", "<w:b/>")
                  + '<w:r w:rsidR="00AB12CD"><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">is due </w:t><w:tab/>'
                  '<w:t>now</w:t><w:br/><w:t>or later</w:t></w:r>')
    (match,) = edits.find_matches(p, "fee is due \tnow\nor")
    runs = edits.isolate(match)
    assert [tags(r) for r in runs] == [["rPr", "t"], ["rPr", "t", "tab", "t", "br", "t"]]
    assert texts(p.findall(qn("w:r"))) == ["The ", "fee ", "is due nowor", " later"]
    assert [r.find(qn("w:rPr"))[0].tag for r in p.findall(qn("w:r"))] == [qn("w:b"), qn("w:b"), qn("w:i"), qn("w:i")]
    assert [r.get(qn("w:rsidR")) for r in p.findall(qn("w:r"))] == [None, None, "00AB12CD", "00AB12CD"]
    assert all(t.get(qn("xml:space")) == "preserve" for r in runs for t in r.findall(qn("w:t")))
    assert inline.to_text(inline.read(p)[0]) == "<b>The fee </b><i>is due \tnow<br/>or later</i>"


def test_every_match_of_one_search_can_be_isolated_in_any_order():
    for order in ((0, 1, 2), (2, 1, 0), (1, 0, 2)):
        p = paragraph(run_xml("abcabc") + run_xml("abc"))
        matches = edits.find_matches(p, "bc")
        for k in order:
            (run,) = edits.isolate(matches[k])
            assert texts([run]) == ["bc"]
        assert texts(p.findall(qn("w:r"))) == ["a", "bc", "a", "bc", "a", "bc"]


def test_a_whole_run_is_isolated_without_a_split():
    p = paragraph(run_xml("one") + run_xml("two") + run_xml("three"))
    before = etree.tostring(p)
    (match,) = edits.find_matches(p, "two")
    assert edits.isolate(match) == [p[1]]
    assert etree.tostring(p) == before


def test_text_is_matched_as_it_is_read():
    p = paragraph("<w:r><w:t>  padded  </w:t></w:r>" + run_xml(" next") + "<w:r><w:noBreakHyphen/><w:cr/></w:r>"
                  '<w:r><w:lastRenderedPageBreak/><w:t>top</w:t></w:r>')
    assert inline.plain(inline.read(p)[0]) == "padded next\u2011\ntop"
    (match,) = edits.find_matches(p, "added next\u2011\nto")
    assert texts(edits.isolate(match)) == ["added", " next", "", "to"]
    assert inline.plain(inline.read(p)[0]) == "padded next\u2011\ntop"
    assert texts(p.findall(qn("w:r"))) == ["p", "added", " next", "", "to", "p"]


@pytest.mark.parametrize("inner, find, found, skipped", [
    (f'{run_xml("a ")}<w:ins w:id="1" {BY}>{run_xml("new ")}{run_xml("text", "<w:b/>")}</w:ins>{run_xml(" b")}',
     "new text", 1, 0),
    (f'{run_xml("a ")}<w:ins w:id="1" {BY}>{run_xml("new")}</w:ins>{run_xml(" b")}', "a new", 0, 1),
    (f'{run_xml("a ")}<w:ins w:id="1" {BY}>{run_xml("new")}</w:ins>{run_xml(" b")}', "new b", 0, 1),
    (f'{run_xml("ab")}<w:del w:id="1" {BY}><w:r><w:delText>x</w:delText></w:r></w:del>{run_xml("cd")}', "bc", 0, 1),
    (f'{run_xml("ab")}<w:del w:id="1" {BY}><w:r><w:delText>x</w:delText></w:r></w:del>{run_xml("cd")}', "x", 0, 0),
    (run_xml("on ") + field_xml("DATE", "25 December") + run_xml(" 2026"), "25", 0, 1),
    (run_xml("on ") + field_xml("DATE", "25 December") + run_xml(" 2026"), "DATE", 0, 0),
    (run_xml("on ") + field_xml("DATE", "25 December") + run_xml(" 2026"), "on  2026", 0, 0),
    (run_xml("on ") + field_xml("DATE", "25 December") + run_xml(" 2026"), "December 2026", 0, 1),
    (f'{run_xml("see ")}<w:hyperlink w:anchor="x">{run_xml("the top")}</w:hyperlink>{run_xml(" there")}',
     "the", 1, 1),
    (f'<w:fldSimple w:instr=" AUTHOR ">{run_xml("Clara")}</w:fldSimple>{run_xml(" Clara")}', "Clara", 1, 1),
    (f'<w:sdt><w:sdtContent>{run_xml("pick")}</w:sdtContent></w:sdt>{run_xml(" pick")}', "pick", 1, 1),
    (run_xml("a") + '<w:r><w:drawing/></w:r>' + run_xml("b"), "ab", 0, 1),
    (run_xml("a") + '<w:r><w:br w:type="page"/></w:r>' + run_xml("b"), "ab", 0, 1),
    ('<w:r><w:t>a</w:t><w:footnoteReference w:id="2"/><w:t>b</w:t></w:r>' + run_xml("ab"), "ab", 1, 1),
    (run_xml("a") + '<w:r><w:commentReference w:id="0"/></w:r>' + run_xml("b"), "ab", 0, 1),
    (run_xml("a") + '<w:commentRangeEnd w:id="0"/><w:bookmarkStart w:id="1" w:name="x"/><w:proofErr w:type="spellEnd"/>'
     + run_xml("b"), "ab", 1, 0),
    (f'<w:hyperlink w:anchor="x">{run_xml("a")}</w:hyperlink>{run_xml("aa")}', "aa", 1, 1),
    (f'<w:hyperlink w:anchor="x">{run_xml("aaaa")}</w:hyperlink>', "aa", 0, 2),
    (field_xml("PAGE", "1")[:-len('<w:r><w:fldChar w:fldCharType="end"/></w:r>')], "1", 0, 1),
    (run_xml("1") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>' + run_xml("1"), "1", 1, 1),
])
def test_what_is_a_match_and_what_is_skipped(inner, find, found, skipped):
    p = paragraph(inner)
    before = etree.tostring(p)
    assert (len(edits.find_matches(p, find)), edits.skipped_matches(p, find)) == (found, skipped)
    assert etree.tostring(p) == before


def test_a_match_across_a_bookmark_leaves_the_bookmark_in_place():
    document = written([])
    p = para(document, run_xml("The fee") + '<w:bookmarkStart w:id="1" w:name="x"/>' + run_xml(" is due")
             + '<w:bookmarkEnd w:id="1"/>')
    apply(document, [{"op": "replace_text", "find": "fee is", "with": "sum was"}])
    assert anchors(p) == ["run", "run", "bookmarkstart 1", "run", "bookmarkend 1"]
    assert shown(document) == ["The sum was due"]


def test_a_match_inside_one_tracked_insertion_stays_inside_it():
    document = written([])
    p = para(document, f'{run_xml("a ")}<w:ins w:id="1" {BY}>{run_xml("new ")}{run_xml("text")}</w:ins>')
    report = apply(document, [{"op": "replace_text", "find": "new text", "with": "words"}])
    ins = p.find(qn("w:ins"))
    assert texts(ins.findall(qn("w:r"))) == ["words"] and texts(p.findall(qn("w:r"))) == ["a "]
    assert report["touched_marks"] == [{"n": 1, "what": ["change"]}]
    apply(document, [{"op": "replace_text", "find": "words", "with": ""}])
    assert items(document) == [{"n": 1, "text": "a ", "has": ["change"]}]
    assert tags(p) == ["r", "ins"] and len(ins) == 0


def test_a_match_does_not_cross_the_mark_of_a_comment():
    document = written([{"text": "The fee is <b>EUR 5,000</b> per month."}])
    comment_on(document, document.paragraphs[0].runs[1])
    before = etree.tostring(document.element)
    refused(document, [{"op": "replace_text", "find": "5,000 per", "with": "6,000 a"}],
            r"'5,000 per' was not found in the document. It occurs 1 time inside a field, link or tracked change, "
            r"or across something that is not text")
    assert etree.tostring(document.element) == before
    report = apply(document, [{"op": "replace_text", "find": "5,000", "with": "6,000"},
                              {"op": "replace_text", "find": "per month", "with": "a month"}])
    assert items(document) == [{"n": 1, "text": "The fee is <b>EUR 6,000</b> a month.", "has": ["comment"]}]
    assert anchors(element(document, 1)) == ["run", "start 0", "run", "run", "end 0", "reference 0", "run", "run",
                                             "run"]
    assert report["touched_marks"] == [{"n": 1, "what": ["comment"]}]


# ---------------------------------------------------------------- a paragraph mark that is a tracked change

def marked(text: str, kind: str = "ins", number: int = 40) -> str:
    """A paragraph whose own mark is someone's tracked change, around plain text."""
    return f'<w:p {W}><w:pPr><w:rPr><w:{kind} w:id="{number}" {BY}/></w:rPr></w:pPr>{run_xml(text)}</w:p>'


def with_marked(kind: str = "ins"):
    """Three items; the third is a paragraph someone inserted (or deleted) as a tracked change."""
    document = plain(2)
    p = parse_xml(marked("The court has jurisdiction.", kind))
    build.append(document, [p])
    assert inline.read(p)[1] == [] and wml.mark_change(p) == {"ins": "inserted", "del": "deleted"}[kind]
    return document, p


@pytest.mark.parametrize("kind", ["ins", "del"])
def test_removing_a_paragraph_whose_mark_is_a_tracked_change_says_so(kind):
    for edit in ({"op": "delete", "n": 3}, {"op": "replace", "n": 3, "block": {"text": "New"}}):
        document, _ = with_marked(kind)
        report = apply(document, [edit])
        assert report["dropped"] == [{"n": 3, "what": ["change"]}]
        assert report["touched_marks"] == [{"n": 3, "what": ["change"]}]


def test_a_new_text_keeps_a_tracked_paragraph_mark_and_names_it_as_touched():
    document, p = with_marked()
    report = apply(document, [{"op": "replace", "n": 3, "text": "The court decides."}])
    assert wml.mark_change(p) == "inserted" and shown(document)[2] == "The court decides."
    assert report == {"elements": [p], "touched_marks": [{"n": 3, "what": ["change"]}]}


def test_a_tracked_change_in_the_text_is_dropped_also_when_the_tracked_mark_stays():
    document, p = with_marked()
    p.append(parse_xml(f'<w:ins {W} w:id="41" {BY}>{run_xml(" Always.")}</w:ins>'))
    report = apply(document, [{"op": "replace", "n": 3, "text": "The court decides."}])
    assert wml.mark_change(p) == "inserted"
    assert report["dropped"] == [{"n": 3, "what": ["change"]}]
    assert report["touched_marks"] == [{"n": 3, "what": ["change"]}]


def test_replace_text_in_a_paragraph_with_a_tracked_mark_names_it_as_touched():
    document, p = with_marked()
    report = apply(document, [{"op": "replace_text", "find": "court", "with": "judge"}])
    assert report["touched_marks"] == [{"n": 3, "what": ["change"]}] and "dropped" not in report
    assert wml.mark_change(p) == "inserted"


def test_a_page_break_or_a_table_with_a_tracked_mark_is_not_removed_silently():
    document = written([{"text": "one"}, {"type": "page_break"}, {"type": "table", "rows": [["a", "b"]]},
                        {"text": "last"}])
    for p in (element(document, 2), next(wml.table_cells(element(document, 3)))[1].find(qn("w:p"))):
        p.insert(0, parse_xml(f'<w:pPr {W}><w:rPr><w:ins w:id="{50 + len(p)}" {BY}/></w:rPr></w:pPr>'))
    document = reopened(document)
    assert items(document)[1]["type"] == "page_break"
    report = apply(document, [{"op": "delete", "n": 2, "to": 3}])
    assert report["dropped"] == [{"n": 2, "what": ["change"]}, {"n": 3, "what": ["change"]}]
    assert report["touched_marks"] == [{"n": 2, "what": ["change"]}, {"n": 3, "what": ["change"]}]


def test_set_cell_names_the_tracked_marks_of_the_paragraphs_it_removes():
    for new, dropped in (({"text": "x"}, True), ({"blocks": [{"text": "x"}]}, True)):
        document = written([{"type": "table", "rows": [[["one", "two"], "other"]]}])
        cell = next(wml.table_cells(element(document, 1)))[0]
        cell.findall(qn("w:p"))[1].insert(0, parse_xml(f'<w:pPr {W}><w:rPr><w:ins w:id="60" {BY}/></w:rPr></w:pPr>'))
        report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 1, **new}])
        assert report["dropped"] == [{"n": 1, "what": ["change"]}]
        assert report["touched_marks"] == [{"n": 1, "what": ["change"]}]


def test_set_cell_text_keeps_the_tracked_mark_of_the_paragraph_it_keeps():
    document = written([{"type": "table", "rows": [["one", "other"]]}])
    first = next(wml.table_cells(element(document, 1)))[0].find(qn("w:p"))
    first.insert(0, parse_xml(f'<w:pPr {W}><w:rPr><w:ins w:id="60" {BY}/></w:rPr></w:pPr>'))
    report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 1, "text": "x"}])
    assert wml.mark_change(first) == "inserted"
    assert report == {"elements": [element(document, 1)], "touched_marks": [{"n": 1, "what": ["change"]}]}


# ---------------------------------------------------------------- a field that spans paragraphs

OPENS = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
         '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>'
         '<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
CLOSES = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'


def contents():
    """Six items: a title, a table of contents of three lines (one field from the first to the last), and
    two paragraphs of text."""
    document = written([{"text": "Agreement"}])
    lines = [para(document, OPENS + run_xml("Fees 2")), para(document, run_xml("Fees and costs 3")),
             para(document, run_xml("Term 4") + CLOSES + run_xml(" Fees"))]
    para(document, run_xml("Fees are due."))
    para(document, run_xml("The Term is a year."))
    assert [item.get("has") for item in items(document)] == [None, ["field"], ["field"], ["field"], None, None]
    return document, lines


def test_replace_text_leaves_the_lines_of_a_field_that_spans_paragraphs():
    document, lines = contents()
    before = [etree.tostring(p) for p in lines[:2]]
    report = apply(document, [{"op": "replace_text", "find": "Fees", "with": "Rates", "all": True}])
    assert report["replace_text"] == [{"find": "Fees", "count": 2, "skipped": 2}]
    assert [etree.tostring(p) for p in lines[:2]] == before
    assert [item["text"] for item in items(document)] == ["Agreement", "Fees 2", "Fees and costs 3",
                                                          "Term 4 Rates", "Rates are due.", "The Term is a year."]


def test_replace_text_by_n_skips_a_line_inside_a_field_too():
    document, lines = contents()
    before = etree.tostring(lines[1])
    refused(document, [{"op": "replace_text", "n": 3, "find": "costs", "with": "rates"}],
            r"'costs' was not found in item 3. It occurs 1 time inside a field")
    refused(document, [{"op": "replace_text", "n": 3, "find": "s", "with": "z", "all": False}],
            r"'s' was not found in item 3. It occurs 3 times inside a field")
    report = apply(document, [{"op": "replace_text", "n": 3, "find": "costs", "with": "rates", "all": True}])
    assert report["replace_text"] == [{"find": "costs", "count": 0, "skipped": 1}]
    assert etree.tostring(lines[1]) == before


def test_matches_know_a_paragraph_that_begins_inside_a_field():
    p = paragraph(run_xml("Fees and costs 3"))
    assert len(edits.find_matches(p, "costs")) == 1 and edits.skipped_matches(p, "costs") == 0
    assert edits.find_matches(p, "costs", in_field=True) == []
    assert edits.skipped_matches(p, "costs", in_field=True) == 1
    ends = paragraph(run_xml("Term 4") + CLOSES + run_xml(" Term"))
    assert len(edits.find_matches(ends, "Term", in_field=True)) == 1
    assert edits.skipped_matches(ends, "Term", in_field=True) == 1


def test_a_paragraph_put_inside_a_field_by_the_same_call_is_skipped_too():
    document, _ = contents()
    report = apply(document, [{"op": "insert", "after": 2, "blocks": [{"text": "Fees new 9"}]},
                              {"op": "replace_text", "find": "Fees", "with": "Rates", "all": True}])
    assert report["replace_text"] == [{"find": "Fees", "count": 2, "skipped": 3}]
    assert items(document)[2]["text"] == "Fees new 9"


def test_a_line_stays_skipped_when_the_call_rewrote_the_paragraph_that_opened_its_field():
    document, lines = contents()
    before = etree.tostring(lines[1])
    report = apply(document, [{"op": "replace", "n": 2, "text": "Contents"},
                              {"op": "replace_text", "find": "Fees", "with": "Rates", "all": True}])
    assert report["dropped"] == [{"n": 2, "what": ["field"]}]
    assert report["replace_text"] == [{"find": "Fees", "count": 2, "skipped": 1}]
    assert etree.tostring(lines[1]) == before


@pytest.mark.parametrize("edit", [{"op": "replace", "n": 3, "text": "Costs 3"}, {"op": "delete", "n": 3},
                                  {"op": "replace", "n": 3, "block": {"text": "Costs 3"}}])
def test_rewriting_or_removing_a_line_inside_a_field_says_a_field_was_dropped(edit):
    document, _ = contents()
    report = apply(document, [edit])
    assert report["dropped"] == [{"n": 3, "what": ["field"]}]


def test_set_cell_says_a_field_was_dropped_for_a_cell_inside_a_field_that_spans_paragraphs():
    for new in ({"text": "x"}, {"blocks": [{"text": "x"}]}):
        document = written([{"type": "table", "rows": [["one", "two", "three"]]}, {"text": "after"}])
        cells = next(wml.table_cells(element(document, 1)))
        cells[0].find(qn("w:p")).extend(parse_xml(f"<w:p {W}>{OPENS}</w:p>"))
        cells[2].find(qn("w:p")).extend(parse_xml(f"<w:p {W}>{CLOSES}</w:p>"))
        assert items(document)[0]["rows"][0][1] == [{"text": "two", "has": ["field"]}]
        report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 2, **new}])
        assert report["dropped"] == [{"n": 1, "what": ["field"]}]


def test_a_field_that_spans_the_paragraphs_of_a_footer_is_skipped_there():
    document = written([{"text": "Fees are due."}])
    headers.set_text(document, "footer", "Fees")
    document = reopened(document)
    footer = document.sections[0].footer._element
    first = footer.find(qn("w:p"))
    first.addprevious(parse_xml(f"<w:p {W}>{OPENS}{run_xml('Fees first')}</w:p>"))
    first.addnext(parse_xml(f"<w:p {W}>{CLOSES}{run_xml('Fees last')}</w:p>"))
    before = etree.tostring(first)
    report = apply(document, [{"op": "replace_text", "find": "Fees", "with": "Rates", "all": True, "headers": True}])
    assert report["replace_text"] == [{"find": "Fees", "count": 2, "skipped": 2}]
    assert etree.tostring(first) == before
    assert shown(document) == ["Rates are due."]
    assert [inline.plain(inline.read(p)[0]) for p in footer.findall(qn("w:p"))][1:] == ["Fees", "Rates last"]


# ---------------------------------------------------------------- a tracked change of a run's look

def test_a_match_does_not_span_runs_when_one_carries_a_tracked_change_of_its_look():
    document = written([{"text": "plain"}])
    change = f'<w:b/><w:rPrChange w:id="7" {BY}><w:rPr/></w:rPrChange>'
    p = para(document, run_xml("Payment ") + run_xml("terms", change) + run_xml(" apply ") + run_xml("now"))
    before = etree.tostring(p)
    for find in ("Payment terms", "terms apply", "t terms a", "s apply now"):
        assert edits.find_matches(p, find) == [] and edits.skipped_matches(p, find) == 1, find
    refused(document, [{"op": "replace_text", "find": "Payment terms", "with": "Fees"}],
            r"'Payment terms' was not found in the document. It occurs 1 time inside a field, link or tracked change")
    report = apply(document, [{"op": "replace_text", "find": "Payment terms", "with": "Fees", "all": True}])
    assert report["replace_text"] == [{"find": "Payment terms", "count": 0, "skipped": 1}]
    assert etree.tostring(p) == before
    # wholly inside the one run it is a match, and so is one across runs that carry no such change
    report = apply(document, [{"op": "replace_text", "find": "erm", "with": "ERM"},
                              {"op": "replace_text", "find": "apply now", "with": "hold"}])
    assert report["replace_text"] == [{"find": "erm", "count": 1, "skipped": 0},
                                      {"find": "apply now", "count": 1, "skipped": 0}]
    runs = p.findall(qn("w:r"))
    assert texts(runs) == ["Payment ", "t", "ERM", "s", " ", "hold"]
    assert [len(r.findall(f'{qn("w:rPr")}/{qn("w:rPrChange")}')) for r in runs] == [0, 1, 1, 1, 0, 0]
    assert report["touched_marks"] == [{"n": 2, "what": ["change"]}]


# ---------------------------------------------------------------- any tracked revision an item holds

CHANGE_OF = f'w:id="40" {BY}'
REVISED = {     # paragraph properties that hold someone's tracked revision, by what it is
    "paragraph properties": f'<w:pPr><w:jc w:val="center"/><w:pPrChange {CHANGE_OF}><w:pPr/></w:pPrChange></w:pPr>',
    "the mark's look": f'<w:pPr><w:rPr><w:b/><w:rPrChange {CHANGE_OF}><w:rPr/></w:rPrChange></w:rPr></w:pPr>',
    "the numbering": ('<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/>'
                      f'<w:ins {CHANGE_OF}/></w:numPr></w:pPr>'),
}
ONLY_CHANGE = [{"n": 3, "what": ["change"]}]


def with_revised(properties: str):
    """Three items; the third is a paragraph of plain text whose properties hold a tracked revision."""
    document = plain(2)
    p = para(document, properties + run_xml("The court has jurisdiction."))
    assert inline.read(p)[1] == [] and wml.mark_change(p) is None
    return document, p


@pytest.mark.parametrize("what", REVISED)
def test_removing_a_paragraph_with_a_tracked_change_of_its_properties_says_so(what):
    for edit in ({"op": "delete", "n": 3}, {"op": "replace", "n": 3, "block": {"text": "New"}}):
        document, _ = with_revised(REVISED[what])
        report = apply(document, [edit])
        assert report["dropped"] == ONLY_CHANGE and report["touched_marks"] == ONLY_CHANGE


@pytest.mark.parametrize("what", REVISED)
def test_a_new_text_keeps_a_tracked_change_of_the_properties_and_names_it_as_touched(what):
    for edit in ({"op": "replace", "n": 3, "text": "The court decides."},
                 {"op": "replace_text", "find": "court", "with": "judge"}):
        document, p = with_revised(REVISED[what])
        before = etree.tostring(p.find(qn("w:pPr")))
        report = apply(document, [edit])
        assert etree.tostring(p.find(qn("w:pPr"))) == before
        assert "dropped" not in report and report["touched_marks"] == ONLY_CHANGE


@pytest.mark.parametrize("inner", [
    f'<w:r><w:rPr><w:ins {CHANGE_OF}/></w:rPr><w:t>The court has jurisdiction.</w:t></w:r>',
    (f'<w:customXmlInsRangeStart {CHANGE_OF}/>{run_xml("The court has jurisdiction.")}'
     '<w:customXmlInsRangeEnd w:id="40"/>'),
])
def test_a_tracked_revision_the_reading_does_not_name_is_still_dropped_with_the_text(inner):
    for edit in ({"op": "replace", "n": 3, "text": "The court decides."}, {"op": "delete", "n": 3}):
        document = plain(2)
        p = para(document, inner)
        assert "change" not in inline.read(p)[1]
        report = apply(document, [edit])
        assert [entry for entry in report["dropped"] if "change" in entry["what"]] and len(report["dropped"]) == 1
        assert report["touched_marks"] == ONLY_CHANGE


def revised_table(what: str):
    """Three items; the second is a table of plain cells that holds one tracked revision in its properties."""
    document = written([{"text": "one"}, {"type": "table", "rows": TABLE}, {"text": "last"}])
    table = element(document, 2)
    row = table.findall(qn("w:tr"))[1]
    if what == "table properties":
        table.find(qn("w:tblPr")).append(parse_xml(f'<w:tblPrChange {W} {CHANGE_OF}><w:tblPr/></w:tblPrChange>'))
    elif what == "an inserted row":
        row.insert(0, parse_xml(f'<w:trPr {W}><w:ins {CHANGE_OF}/></w:trPr>'))
    elif what == "cell properties":
        cell = row.findall(qn("w:tc"))[1]
        cell.find(qn("w:tcPr")).append(parse_xml(f'<w:tcPrChange {W} {CHANGE_OF}><w:tcPr/></w:tcPrChange>'))
    assert all(inline.read(p)[1] == [] for p in paragraphs_of(table))
    return document


TABLE_REVISIONS = ["table properties", "an inserted row", "cell properties"]


@pytest.mark.parametrize("what", TABLE_REVISIONS)
def test_removing_a_table_with_a_tracked_change_of_its_properties_says_so(what):
    for edit in ({"op": "delete", "n": 2}, {"op": "replace", "n": 2, "block": {"text": "New"}}):
        document = revised_table(what)
        report = apply(document, [edit])
        only = [{"n": 2, "what": ["change"]}]
        assert report["dropped"] == only and report["touched_marks"] == only


@pytest.mark.parametrize("what", TABLE_REVISIONS)
def test_writing_a_cell_leaves_and_does_not_name_the_revisions_of_the_table_around_it(what):
    document = revised_table(what)
    revision = next(el for el in element(document, 2).iter() if el.get(qn("w:author")))
    report = apply(document, [{"op": "set_cell", "n": 2, "row": 2, "col": 2, "text": "200"}])
    assert revision.getparent() is not None and report == {"elements": [element(document, 2)]}


@pytest.mark.parametrize("what", REVISED)
def test_set_cell_names_a_tracked_change_of_the_properties_it_removes_and_keeps(what):
    change = parse_xml(f"<w:p {W}>{REVISED[what]}</w:p>")[0]
    only = [{"n": 1, "what": ["change"]}]
    for at, new, dropped in ((1, {"text": "x"}, True), (0, {"text": "x"}, False),
                             (0, {"blocks": [{"text": "x"}]}, True)):
        document = written([{"type": "table", "rows": [[["one", "two"], "other"]]}])
        cell = next(wml.table_cells(element(document, 1)))[0]
        p = cell.findall(qn("w:p"))[at]
        for old in p.findall(qn("w:pPr")):
            p.remove(old)
        p.insert(0, parse_xml(etree.tostring(change)))
        report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 1, **new}])
        assert report.get("dropped") == (only if dropped else None), (at, new)
        assert report["touched_marks"] == only
        assert (p.getparent() is not None) == (not dropped)


def test_set_cell_names_the_revision_of_a_table_inside_the_cell():
    document = written([{"type": "table", "rows": [["one", "other"]]}])
    cell = next(wml.table_cells(element(document, 1)))[0]
    inner = parse_xml(f'<w:tbl {W}><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblPrChange {CHANGE_OF}><w:tblPr/>'
                      '</w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>'
                      f'<w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr><w:p>{run_xml("in")}</w:p></w:tc>'
                      '</w:tr></w:tbl>')
    cell.find(qn("w:p")).addnext(inner)
    inner.addnext(parse_xml(f"<w:p {W}/>"))
    report = apply(document, [{"op": "set_cell", "n": 1, "row": 1, "col": 1, "text": "x"}])
    only = [{"n": 1, "what": ["change"]}]
    assert report["dropped"] == only and report["touched_marks"] == only


# ---------------------------------------------------------------- ids of a split are new in the whole package

def package_ids(document, *names: str) -> list[int]:
    """The w:id of every element of these names in every part of the stored file."""
    found = []
    with zipfile.ZipFile(io.BytesIO(saved(document))) as package:
        for name in package.namelist():
            if name.endswith(".xml"):
                root = etree.fromstring(package.read(name))
                found += [int(el.get(qn("w:id"))) for el in root.iter(*(qn(f"w:{one}") for one in names))]
    return found


def with_a_revision_in_the_header():
    """A body run with a tracked change of its look under id 7, and an insertion under id 8 in the header."""
    document = written([{"text": "plain"}])
    headers.set_text(document, "header", "Top")
    document = reopened(document)
    header = next(rel.target_part.element for rel in document.part.rels.values() if rel.reltype == RT.HEADER)
    header.find(qn("w:p")).append(parse_xml(f'<w:ins {W} w:id="8" {BY}>{run_xml(" draft")}</w:ins>'))
    p = para(document, run_xml("one two three", f'<w:b/><w:rPrChange w:id="7" {BY}><w:rPr/></w:rPrChange>'))
    return document, p


def test_a_split_takes_ids_no_other_part_of_the_package_uses():
    document, p = with_a_revision_in_the_header()
    apply(document, [{"op": "replace_text", "find": "two", "with": "2"}])
    assert [int(el.get(qn("w:id"))) for el in p.iter(qn("w:rPrChange"))] == [7, 9, 10]
    assert sorted(package_ids(document, "ins", "del", "rPrChange")) == [7, 8, 9, 10]


def test_a_call_that_splits_no_tracked_run_does_not_read_the_package_for_ids(monkeypatch):
    def read(document):
        raise AssertionError("the package was read for its ids")

    monkeypatch.setattr(tracked, "_ids", read)
    document = agreement()
    apply(document, [{"op": "replace_text", "find": "los", "with": "LOS"}, {"op": "delete", "n": 2},
                     {"op": "insert", "at": "end", "blocks": [{"text": "New"}]},
                     {"op": "replace", "n": 3, "text": "Reach"}])
    assert shown(document)[-2:] == ["CLOSing", "New"]
    document, _ = with_a_revision_in_the_header()
    with pytest.raises(AssertionError, match="read for its ids"):
        edits.apply(document, [{"op": "replace_text", "find": "two", "with": "2"}])


def test_isolate_on_its_own_takes_ids_above_those_of_the_part():
    p = paragraph(run_xml("one two", f'<w:rPrChange w:id="7" {BY}><w:rPr/></w:rPrChange>'))
    (match,) = edits.find_matches(p, "two")
    edits.isolate(match)
    assert [el.get(qn("w:id")) for el in p.iter(qn("w:rPrChange"))] == ["7", "8"]


# ---------------------------------------------------------------- many calls made at random

ANCHORS = tuple(qn(f"w:{name}") for name in ("commentRangeStart", "commentRangeEnd", "commentReference",
                                             "bookmarkStart", "bookmarkEnd"))


def anchor_places(document) -> dict:
    """Every anchor of the body by tag and id: its place in document order and the paragraph it is in."""
    places = {}
    for at, el in enumerate(document.element.body.iter()):
        if el.tag in ANCHORS:
            key = (etree.QName(el).localname, el.get(qn("w:id")))
            assert key not in places, f"{key} is there twice"
            places[key] = (at, next(el.iterancestors(qn("w:p")), None))
    return places


def without_anchors(el) -> bytes:
    """The element as it would be had no anchor ever been in it."""
    copy = parse_xml(etree.tostring(el))
    for anchor in list(copy.iter(*ANCHORS)):
        holder = anchor if anchor.tag != qn("w:commentReference") else anchor.getparent()
        holder.getparent().remove(holder)
    return etree.tostring(copy)


def paragraphs_of(item) -> list:
    if item.tag == qn("w:p"):
        return [item]
    return [p for row in wml.table_cells(item) for cell in row for p in wml.paragraphs(cell)]


def random_document(rng):
    """A document of paragraphs and tables with comments and bookmarks over them, and what it shows."""
    blocks, model = [], []
    for k in range(1, rng.randint(4, 11)):
        if k > 1 and "text" in blocks[-1] and rng.random() < 0.2:
            blocks.append({"type": "table", "rows": [[f"T{k}a alpha", f"T{k}b"]]})
            model.append([[f"T{k}a alpha", f"T{k}b"]])
        else:
            blocks.append({"text": f"P{k} alpha beta"})
            model.append(f"P{k} alpha beta")
    document = written(blocks)
    paragraphs = [[Paragraph(p, None) for p in paragraphs_of(item)] for item in reading.item_elements(document)]
    for mark in range(rng.randint(0, 4)):
        first, last = sorted(rng.randrange(len(model)) for _ in range(2))
        if rng.random() < 0.5:
            comment_on(document, paragraphs[first][0].runs[0], paragraphs[last][-1].runs[0])
        else:
            paragraphs[first][0]._p.insert(0, parse_xml(f'<w:bookmarkStart {W} w:id="{900 + mark}" w:name="b{mark}"/>'))
            paragraphs[last][-1]._p.append(parse_xml(f'<w:bookmarkEnd {W} w:id="{900 + mark}"/>'))
    return reopened(document), model


def texts_shown(document) -> list:
    """What the document shows by its texts alone, whatever else a paragraph holds; a page break that
    carries an anchor reads as an empty paragraph that has a page break, and is a page break here."""
    def text(item):
        if isinstance(item, str):
            return item
        return "<page break>" if "page_break" in (item.get("type"), *item.get("has", ())) else item["text"]

    def cell(content):
        said = [text(one) for one in content] if isinstance(content, list) else [content]
        return said[0] if len(said) == 1 else said

    return [[[cell(content) for content in row] for row in item["rows"]] if item.get("type") == "table"
            else text(item) for item in items(document)]


def renamed(shows):
    """What is shown after every alpha became gamma."""
    return [renamed(one) for one in shows] if isinstance(shows, list) else shows.replace("alpha", "gamma")


def random_call(rng, model: list) -> tuple[list, list, set]:
    """The edits of one call on a document that shows ``model``, what it shows afterwards, and the items
    the call names."""
    count = len(model)
    free = set(range(1, count + 1))
    call, final = [], {n: [text] for n, text in enumerate(model, 1)}
    before, after, end = ({n: [] for n in free} for _ in range(3))

    def new_blocks(tag: str) -> tuple[list, list]:
        if rng.random() < 0.15:
            return [{"type": "page_break"}], ["<page break>"]
        texts = [f"{tag}.{m} alpha" for m in range(rng.randint(1, 2))]
        return [{"text": text} for text in texts], texts

    for _ in range(rng.randint(0, 2)):
        n = rng.randint(1, count)
        to = min(count, n + rng.randint(0, 2))
        if free.issuperset(range(n, to + 1)):
            free.difference_update(range(n, to + 1))
            alone = to == n and rng.random() < 0.5
            call.append({"op": "delete", "n": n} if alone else {"op": "delete", "n": n, "to": to})
            for k in range(n, to + 1):
                final[k] = []
    for n in rng.sample(sorted(free), min(len(free), rng.randint(0, 3))):
        free.discard(n)
        table = isinstance(model[n - 1], list)
        kind = rng.choice(["block", "cell", "cells"] if table else ["block", "text", "text+set", "set"])
        if kind == "block":
            blocks, texts = new_blocks(f"B{n}")
            final[n] = texts[:1]
            call.append({"op": "replace", "n": n, "block": blocks[0]})
        elif kind in ("text", "text+set"):
            final[n] = [f"R{n} alpha"]
            call.append({"op": "replace", "n": n, "text": f"R{n} alpha"})
        elif kind == "cell":
            final[n] = [[[f"C{n}", model[n - 1][0][1]]]]
            call.append({"op": "set_cell", "n": n, "row": 1, "col": 1, "text": f"C{n}"})
        elif kind == "cells":
            final[n] = [[[model[n - 1][0][0], [f"C{n}", "second alpha"]]]]
            call.append({"op": "set_cell", "n": n, "row": 1, "col": 2, "blocks": [{"text": f"C{n}"},
                                                                                 {"text": "second alpha"}]})
        if kind in ("set", "text+set"):
            call.append({"op": "set", "n": n, "keep_with_next": True})
    named = set(range(1, count + 1)) - free
    for j in range(rng.randint(0, 4)):
        where = rng.choice(["after", "before", "start", "end"])
        call.append({"op": "insert", "blocks": new_blocks(f"I{j}")[0],
                     **({where: rng.randint(1, count)} if where in ("after", "before") else {"at": where})})
    rng.shuffle(call)
    for edit in call:       # blocks put at one place stand in the order of the call
        if edit["op"] == "insert":
            texts = [block.get("text", "<page break>") for block in edit["blocks"]]
            place = after[edit["after"]] if "after" in edit else end[1] if edit.get("at") == "end" else before[
                edit.get("before", 1)]
            place += texts
    shows = [text for n in range(1, count + 1) for text in before[n] + final[n] + after[n]] + end[1]
    if rng.random() < 0.3:
        call.append({"op": "replace_text", "find": "alpha", "with": "gamma", "all": True})
        shows = renamed(shows)
        named = set(range(1, count + 1))
    return call, shows or [""], named


@pytest.mark.parametrize("seed", range(120))
def test_calls_made_at_random_land_right_and_lose_no_anchor(seed):
    rng = random.Random(seed)
    document, model = random_document(rng)
    assert texts_shown(document) == model
    call, shows, named = random_call(rng, model)
    if not call:
        return
    before, places = frozen(document), anchor_places(document)
    stripped = [without_anchors(el) for el, _ in before]
    report = apply(document, call)
    assert texts_shown(document) == shows, call
    after = anchor_places(document)
    assert sorted(after) == sorted(places), call
    assert report.get("anchors_moved", 0) == sum(after[key][1] is not places[key][1] for key in places), call
    for (name, mark), (at, _) in after.items():
        if name.endswith("Start"):
            assert at < after[name.replace("Start", "End"), mark][0], call
        if name == "commentReference":
            assert after["commentRangeEnd", mark][0] < at, call
    for n, (el, _) in enumerate(before, 1):
        if n not in named:
            assert without_anchors(el) == stripped[n - 1] and el.getparent() is not None, (n, call)
    assert report.get("deleted", 0) == sum(len(range(e["n"], e.get("to", e["n"]) + 1)) for e in call
                                           if e["op"] == "delete")
    assert comments_of(document) == len([key for key in places if key[0] == "commentReference"])


@pytest.mark.parametrize("track", [None, {"author": "Mira Okonjo"}])
@pytest.mark.parametrize("edit", [{"op": "delete", "n": 4}, {"op": "replace", "n": 4, "text": "Term 5"}])
def test_the_end_of_a_field_is_not_taken_away_while_its_start_stays(edit, track):
    """Word 16, asked: it then shows the field's code (TOC \\o "1-3") as text."""
    document, _ = contents()
    with pytest.raises(Refused, match="end of a field"):
        apply(document, [edit], track=track)


def test_a_field_of_several_paragraphs_can_go_as_a_whole_or_lose_its_start():
    document, _ = contents()
    assert apply(document, [{"op": "delete", "n": 2, "to": 4}])["deleted"] == 3
    document, _ = contents()
    assert apply(document, [{"op": "delete", "n": 2}])["deleted"] == 1
    document, _ = contents()
    assert apply(document, [{"op": "delete", "n": 2, "to": 4}], track={"author": "Mira Okonjo"})["tracked"]


def test_two_fields_cannot_hide_each_other_from_the_guard():
    """The first field loses its start (harmless), the second its end: the second is the one Word shows as
    code, and an end left over earlier in the text closes nothing."""
    document = written([{"text": "Agreement"}])
    for _ in range(2):
        para(document, OPENS + run_xml("Fees 2"))
        para(document, run_xml("Term 4") + CLOSES)
    para(document, run_xml("Last"))
    for track in (None, {"author": "Mira Okonjo"}):
        with pytest.raises(Refused, match="end of a field"):
            apply(reopened(document), [{"op": "replace", "n": 2, "text": "x"}, {"op": "replace", "n": 5, "text": "y"}],
                  track=track)


def test_no_revision_leaves_the_document_unnamed_whatever_the_edit():
    """The floor under every edit's own report: here `set` takes a paragraph out of its list, and with the
    numbering properties goes someone's tracked change of the numbering."""
    document = written([{"text": "One", "list": "clauses"}, {"text": "Two"}], {"clauses": ["1."]})
    num_pr = document.element.body[0].pPr.numPr
    num_pr.append(parse_xml(f'<w:numberingChange {W} w:id="90" w:author="Alice" w:date="2026-01-01T00:00:00Z" '
                            'w:original="%1:1:0:."/>'))
    report = apply(document, [{"op": "set", "n": 1, "list": None}])
    assert report["dropped"] == [{"n": 1, "what": ["change"]}]
    assert report["touched_marks"] == [{"n": 1, "what": ["change"]}]
