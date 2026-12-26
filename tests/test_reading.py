"""Item addresses, printed numbers, document facts and paging in the accepted view."""
from __future__ import annotations

import io
import json

import docx
import pytest
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

import default_base
import numbering
import reading
from refusal import Refused


def _xml(tag, content):
    return parse_xml(f'<w:{tag} {nsdecls("w")}>{content}</w:{tag}>')


def _number(p, nid, level=0):
    props = p._p.get_or_add_pPr()
    props.append(_xml("numPr", f'<w:ilvl w:val="{level}"/><w:numId w:val="{nid}"/>'))
    return p


@pytest.fixture
def agreement():
    doc = docx.Document()
    root = doc.part.numbering_part.element
    aid = numbering.add_definition(root, "terms", ["1", "1.1", "(a)", "(i)"])
    nid = numbering.num_for(root, aid)
    title = doc.add_heading("Terms", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    blocks = [title._p]
    for level, text in enumerate(["Scope", "Work", "Time", "Start"]):
        blocks.append(_number(doc.add_paragraph(text), nid, level)._p)
    nid = numbering.num_for(root, aid, restart_level=0)
    blocks.append(_number(doc.add_paragraph("Again"), nid)._p)
    table = doc.add_table(rows=2, cols=3)
    blocks.append(table._tbl)
    table.cell(0, 0).merge(table.cell(0, 1)).paragraphs[0].add_run("Span")
    table.cell(0, 2).merge(table.cell(1, 2)).paragraphs[0].add_run("Down")
    _number(table.cell(1, 0).paragraphs[0], nid, 1).add_run("Inside")
    nested = table.cell(1, 1).add_table(rows=1, cols=1)
    nested.cell(0, 0).paragraphs[0].add_run("Deep").bold = True
    sdt = _xml("sdt", "<w:sdtContent><w:p><w:r><w:t>Control</w:t></w:r></w:p></w:sdtContent>")
    table._tbl.addnext(sdt)
    blocks.append(sdt[0][0])
    blocks.append(doc.add_page_break()._p)
    p = doc.add_paragraph()
    p._p.append(_xml("ins", "<w:r><w:t>Added</w:t></w:r>"))
    blocks.append(p._p)
    for text in ["Join", "Last"]:
        p = _number(doc.add_paragraph(text), nid)
        p._p.pPr.append(_xml("rPr", "<w:del/>"))
        blocks.append(p._p)
    return doc, blocks


def test_items(agreement):
    doc, blocks = agreement
    result = reading.items(doc)
    assert result == [
        dict(n=1, style="Title", text="Terms", align="center"),
        dict(n=2, list="terms", level=1, number="1", text="Scope"),
        dict(n=3, list="terms", level=2, number="1.1", text="Work"),
        dict(n=4, list="terms", level=3, number="(a)", text="Time"),
        dict(n=5, list="terms", level=4, number="(i)", text="Start"),
        dict(n=6, list="terms", level=1, number="1", restart=True, text="Again"),
        dict(n=7, type="table", borders=False, rows=[
            [dict(span=2, content="Span"), "Down"],
            [[dict(list="terms", level=2, number="1.1", text="Inside")],
             ["", dict(type="table", rows=[["<b>Deep</b>"]]), ""], dict(joined_above=True)]]),
        dict(n=8, text="Control"),
        dict(n=9, type="page_break"),
        dict(n=10, text="Added", has=["change"]),
        dict(n=11, text="Join", change="deleted", joins_next=True),
        dict(n=12, text="Last", change="deleted", list="terms", level=1, number="2", number_approx=True),
    ]
    assert reading.item_elements(doc) == blocks
    assert [blocks[item["n"] - 1] for item in result] == blocks
    assert reading.around(result, [10, 2, 3, 10]) == result[:5] + result[7:]
    assert reading.facts(doc)["lists"]["terms"] == ["1", "1.1", "(a)", "(i)"]


def _read(doc, **options):
    return reading.read(doc, doc_id="d", filename="terms.docx", version=3, **options)


def test_paging(agreement):
    doc, _ = agreement
    first = _read(doc, limit=2)
    assert first["next_start"] == 3 and first["page"]["sections"] == 1
    assert first["filename"] == "terms.docx"
    assert first["items"] == reading.items(doc)[:2]
    assert _read(doc, start=13) == dict(doc_id="d", version=3, items_total=12, items=[], next_start=None)
    assert _read(doc, start=7, contains="Deep")["items"] == reading.items(doc)[6:7]
    assert not _read(doc, contains="deep")["items"]
    p = doc.add_paragraph("A")
    p.add_run("BC").italic = True
    assert _read(doc, contains="ABC")["items"] == [dict(n=13, text="A<i>BC</i>")]
    for options in [dict(start=0), dict(limit=0), dict(limit=501)]:
        with pytest.raises(Refused):
            _read(doc, **options)


def test_character_budget():
    doc = docx.Document()
    overhead = len(json.dumps(dict(n=1, text="")))
    for text in ["é" * (24000 - 2 * overhead - 1), "x", "y", "z" * 25000, "end"]:
        doc.add_paragraph(text)
    assert _read(doc)["next_start"] == 3
    assert _read(doc, start=3)["next_start"] == 4
    page = _read(doc, start=4)
    assert page["items"] == [dict(n=4, text="z" * 25000)] and page["next_start"] == 5
    assert _read(doc, start=5)["next_start"] is None


def test_facts():
    doc = docx.Document(io.BytesIO(default_base.build()))
    facts = reading.facts(doc)
    assert facts["page"] == dict(size="A4", orientation="portrait", sections=1,
                                 margins_mm=dict(top=25, left=25, right=25, bottom=25),
                                 different_first_page=False)
    assert facts["header"] == facts["footer"] == {"other": ""}
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Mm(279.4), Mm(215.9)
    p = doc.add_paragraph("Note")
    doc.add_comment(p.runs, text="Check", author="Editor")
    p._p.append(_xml("r", "<w:footnoteReference/><w:endnoteReference/>"))
    p._p.append(_xml("ins", "<w:r><w:t>more</w:t></w:r>"))
    p._p.get_or_add_pPr().append(_xml("rPr", "<w:del/>"))
    facts = reading.facts(doc)
    assert facts["page"]["different_first_page"]
    assert facts["page"]["size"] == "Letter" and facts["page"]["orientation"] == "landscape"
    assert facts["footer"] == {"first": "", "other": ""}
    assert facts["marks"] == dict(comments=1, tracked_changes=2, footnotes=2)
    section.page_width = Mm(250)
    assert reading.facts(doc)["page"]["size"] == dict(width_mm=250, height_mm=215.9)


def test_styles_and_direct_properties():
    doc = docx.Document()
    p = doc.add_heading("One", 1)
    assert p._p.style == "Heading1"
    doc.styles["Heading 1"].hidden = True
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.page_break_before = True
    p._p.pPr.append(_xml("rPr", "<w:ins/>"))
    doc.add_paragraph("Two")._p.get_or_add_pPr().get_or_add_pStyle().val = "Normal"
    doc.add_section()
    assert reading.items(doc) == [
        dict(n=1, text="One", style="Heading 1", align="justify", change="inserted",
             keep_with_next=True, page_break_before=True),
        dict(n=2, text="Two"), dict(n=3, text="", section_break=True)]
    assert reading.facts(doc)["styles"][:2] == ["Heading 1", "Normal"]


def test_table_style_borders_and_has():
    doc = docx.Document()
    table = doc.add_table(1, 1, style="Table Grid")
    table.cell(0, 0).paragraphs[0]._p.append(_xml("hyperlink", "<w:r><w:t>Go</w:t></w:r>"))
    assert reading.items(doc) == [dict(n=1, type="table", style="Table Grid", has=["link"],
                                       rows=[[[dict(text="Go", has=["link"])]]])]
    table.style = None
    borders = _xml("tblBorders", '<w:top w:val="nil"/>')
    table._tbl.tblPr.append(borders)
    assert reading.items(doc)[0]["borders"] is False
    borders[0].set(qn("w:val"), "single")
    assert "borders" not in reading.items(doc)[0]


def test_table_without_explicit_properties():
    doc = docx.Document()
    doc.element.body.insert(0, _xml("tbl", "<w:tr><w:tc><w:p/></w:tc></w:tr>"))
    assert reading.items(doc) == [dict(n=1, type="table", rows=[[""]], borders=False)]


def test_filter_keeps_item_addresses_and_literal_tags():
    doc = docx.Document()
    for text in ["none", "<b>", "skip", "<b>"]:
        doc.add_paragraph(text)
    result = _read(doc, contains="<b>", limit=1)
    assert result["items"] == [dict(n=2, text="&lt;b>")]
    assert result["next_start"] == 4 and result["items_total"] == 4
    assert _read(doc, contains="<b>", start=4)["next_start"] is None


def test_a_table_kept_together_says_so_once():
    import build
    document = docx.Document()
    blocks = [{"type": "table", "keep_together": True, "rows": [["a", "b"], ["c", "d"]]}]
    build.append(document, build.make(document, blocks, build.Lists(document, None), []))
    table = reading.items(document)[-1]
    assert table["keep_together"] is True and table["rows"] == [["a", "b"], ["c", "d"]]


def test_rows_that_may_not_split_are_not_a_table_kept_together():
    import build
    document = docx.Document()
    blocks = [{"type": "table", "rows": [[[{"text": "a", "keep_with_next": True}], "b"], ["c", "d"]]}]
    build.append(document, build.make(document, blocks, build.Lists(document, None), []))
    for tr in document.element.body.iter(qn("w:tr")):
        tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    table = reading.items(document)[-1]
    assert "keep_together" not in table
    assert table["rows"] == [[[{"text": "a", "keep_with_next": True}], "b"], ["c", "d"]]


def test_a_paragraph_inside_a_field_of_several_paragraphs_says_field():
    document = docx.Document()
    first, middle, last, after = (document.add_paragraph() for _ in range(4))
    w = nsdecls("w")
    first._p.append(parse_xml(f'<w:r {w}><w:fldChar w:fldCharType="begin"/></w:r>'))
    first._p.append(parse_xml(f'<w:r {w}><w:instrText> TOC \\o "1-3" </w:instrText></w:r>'))
    first._p.append(parse_xml(f'<w:r {w}><w:fldChar w:fldCharType="separate"/></w:r>'))
    first.add_run("Services 1")
    middle.add_run("Payment terms 2")
    last.add_run("Term 3")
    last._p.append(parse_xml(f'<w:r {w}><w:fldChar w:fldCharType="end"/></w:r>'))
    after.add_run("Payment terms are thirty days.")
    items = reading.items(document)
    assert items[1] == {"n": 2, "text": "Payment terms 2", "has": ["field"]}
    assert "field" in items[2]["has"] and "has" not in items[3]
