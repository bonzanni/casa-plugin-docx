"""Header and footer reads, page selection, preservation and loss reports."""
from __future__ import annotations

import io

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt

import headers
from refusal import Refused


def test_fresh_parts_and_arguments():
    doc = docx.Document()
    assert headers.read(doc) == dict(header={"other": ""}, footer={"other": ""}, sections=1)
    assert doc.sections[0].header.is_linked_to_previous
    assert headers.set_from_argument(doc, "header", "<b>All</b>") == []
    assert not doc.sections[0].header.is_linked_to_previous
    assert headers.set_from_argument(doc, "footer", {"first": "One", "other": "Rest"}) == []
    assert headers.read(doc) == dict(header=dict(first="<b>All</b>", other="<b>All</b>"),
                                     footer=dict(first="One", other="Rest"), sections=1)
    for value in [False, 1, None, [], {"odd": ""}, {"first": 1}, {"even": "Even"}]:
        with pytest.raises(Refused):
            headers.set_from_argument(doc, "header", value)


def test_complex_fields_keep_run_size():
    doc = docx.Document()
    p = doc.sections[0].footer.paragraphs[0]
    for label, code in [("Page ", "PAGE"), (" of ", "NUMPAGES")]:
        p.add_run(label)
        for xml in ['<w:fldChar w:fldCharType="begin"/>', f'<w:instrText> {code} </w:instrText>',
                    '<w:fldChar w:fldCharType="separate"/>', '<w:t>1</w:t>', '<w:fldChar w:fldCharType="end"/>']:
            p._p.append(parse_xml(f'<w:r {nsdecls("w")}>{xml}</w:r>'))
    for run in p.runs:
        run.font.size = Pt(8)
    assert headers.read(doc)["footer"] == {"other": "Page <page/> of <pages/>"}
    text = "Pagina <page/> van <pages/>"
    assert headers.set_text(doc, "footer", text) == []
    assert headers.read(doc)["footer"] == {"other": text}
    assert len(p.runs) == 12 and all(run.font.size == Pt(8) for run in p.runs)


def test_page_kinds():
    doc = docx.Document()
    doc.sections[0].different_first_page_header_footer = True
    doc.settings.odd_and_even_pages_header_footer = True
    for kind in headers.KINDS:
        headers.set_text(doc, "footer", kind, kind)
    assert headers.read(doc)["footer"] == dict(first="first", other="other", even="even")
    headers.set_text(doc, "footer", "All")
    assert headers.read(doc)["footer"] == dict.fromkeys(headers.KINDS, "All")


def test_enable_first_copies_whole_opposite_part():
    doc = docx.Document()
    section = doc.sections[0]
    section.footer.paragraphs[0].add_run("Keep")
    section.footer.add_paragraph("Also")
    section.first_page_footer.paragraphs[0].add_run("Unused")
    assert headers.set_text(doc, "header", "Cover", "first") == [
        dict(part="footer.first", what=["unused text"])]
    assert headers.read(doc)["footer"] == dict(first="Keep", other="Keep")
    assert len(section.first_page_footer.paragraphs) == 2
    assert headers.read(doc)["header"] == dict(first="Cover", other="")


def test_other_only_keeps_first_page():
    doc = docx.Document()
    headers.set_text(doc, "footer", "Original")
    headers.set_text(doc, "footer", "Later", "other")
    assert headers.read(doc)["footer"] == dict(first="Original", other="Later")


def test_picture_refusal_before_any_section_changes():
    doc = docx.Document()
    second = doc.add_section()
    second.footer.is_linked_to_previous = False
    second.footer.paragraphs[0]._p.set(qn("r:embed"), "rId1")
    before = doc.element.xml
    with pytest.raises(Refused, match="footer"):
        headers.set_text(doc, "header", "Cover", "first")
    assert doc.element.xml == before


def test_two_sections():
    doc = docx.Document()
    headers.set_text(doc, "footer", "Old")
    doc.add_section()
    headers.set_text(doc, "header", "First", "first")
    headers.set_text(doc, "footer", "New", "other")
    out = io.BytesIO()
    doc.save(out)
    doc = docx.Document(out)
    assert headers.read(doc)["sections"] == 2
    for section in doc.sections:
        assert section.different_first_page_header_footer
        assert not section.first_page_header.is_linked_to_previous
        assert not section.footer.is_linked_to_previous
        assert section.first_page_header._element.xpath(".//w:t/text()") == ["First"]
        assert section.first_page_footer._element.xpath(".//w:t/text()") == ["Old"]
        assert section.footer._element.xpath(".//w:t/text()") == ["New"]


def test_link_dropped_anchors_and_other_paragraph_kept():
    doc = docx.Document()
    header = doc.sections[0].header
    header.add_paragraph("Keep")
    p = header.paragraphs[0]._p
    p.extend(parse_xml(f'<w:p {nsdecls("w")}><w:bookmarkStart/><w:hyperlink><w:commentRangeStart/>'
                       '<w:r><w:t>old</w:t></w:r></w:hyperlink><w:commentRangeEnd/>'
                       '<w:r><w:commentReference/></w:r><w:bookmarkEnd/></w:p>'))
    assert headers.set_text(doc, "header", "New") == [dict(part="header.other", what=["link"])]
    assert [el.tag for el in p] == [qn("w:" + name) for name in (
        "pPr", "bookmarkStart", "commentRangeStart", "r", "commentRangeEnd", "r", "bookmarkEnd")]
    assert p[-2][0].tag == qn("w:commentReference")
    assert headers.read(doc)["header"] == {"other": "New"}
    assert header._element.xpath(".//w:t/text()") == ["New", "Keep"]


def test_other_only_snapshots_linked_defaults_before_writing():
    doc = docx.Document()
    headers.set_text(doc, "header", "Original")
    doc.add_section()
    headers.set_text(doc, "header", "New", "other")
    for section in doc.sections:
        assert section.first_page_header._element.xpath(".//w:t/text()") == ["Original"]
        assert section.header._element.xpath(".//w:t/text()") == ["New"]


def test_equal_texts_do_not_require_a_first_page_copy():
    doc = docx.Document()
    section = doc.sections[0]
    section.footer.paragraphs[0]._p.set(qn("r:embed"), "rId1")
    headers.set_from_argument(doc, "header", dict(first="Same", other="Same"))
    assert not section.different_first_page_header_footer
    assert headers.read(doc)["header"] == {"other": "Same"}


def test_all_updates_existing_unused_first_without_enabling():
    doc = docx.Document()
    section = doc.sections[0]
    section.first_page_footer.paragraphs[0].add_run("Old")
    headers.set_text(doc, "footer", "New")
    assert not section.different_first_page_header_footer
    assert section.first_page_footer._element.xpath(".//w:t/text()") == ["New"]
