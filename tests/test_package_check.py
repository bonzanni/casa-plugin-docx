import io
import time
import zipfile

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

import package_check
from fixtures import marked_docx, parts_of, rezip, saved, simple_docx, zip_with
from package_check import CheckFailed

MAIN, TYPES, RELS = "word/document.xml", "[Content_Types].xml", "word/_rels/document.xml.rels"


def failure_of(data: bytes) -> str:
    with pytest.raises(CheckFailed) as e:
        package_check.check(data)
    return e.value.what


def swapped(data: bytes, part: str, old: bytes, new: bytes) -> bytes:
    before = parts_of(data)[part]
    assert old in before
    return rezip(data, {part: before.replace(old, new, 1)})


def with_ppr(xml: str) -> bytes:
    """A document whose first paragraph's properties are ``xml``."""
    document = docx.Document()
    p = document.add_paragraph("One")
    p._p.insert(0, parse_xml(f'<w:pPr {nsdecls("w")}>{xml}</w:pPr>'))
    return saved(document)


def with_header() -> bytes:
    document = docx.Document()
    document.sections[0].header.paragraphs[0].text = "Draft"
    return saved(document)


@pytest.mark.parametrize("make", [
    simple_docx, marked_docx, with_header,
    lambda: with_ppr('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
    lambda: with_ppr('<w:numPr><w:numId w:val="0"/></w:numPr>'),
])
def test_a_good_file_passes(make):
    package_check.check(make())


# -- the package ------------------------------------------------------------

def test_not_a_zip():
    assert "ZIP" in failure_of(b"nothing")


def test_a_directory_entry():
    assert "word/" in failure_of(rezip(simple_docx(), {"word/": b""}))


def test_a_repeated_name():
    out = io.BytesIO(simple_docx())
    with zipfile.ZipFile(out, "a") as zf, pytest.warns(UserWarning):
        zf.writestr(MAIN, b"<a/>")
    assert MAIN in failure_of(out.getvalue())


def test_a_part_without_a_content_type():
    what = failure_of(rezip(simple_docx(), {"word/media/a.xyz": b"1"}))
    assert "content type" in what and "word/media/a.xyz" in what


def test_no_content_types_at_all():
    assert TYPES in failure_of(rezip(simple_docx(), {TYPES: None}))


def test_a_relationship_to_a_missing_part():
    what = failure_of(rezip(simple_docx(), {"word/fontTable.xml": None}))
    assert "word/fontTable.xml" in what


def test_an_external_relationship_needs_no_part():
    document = docx.Document()
    document.part.relate_to("https://example.com/a", docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    package_check.check(saved(document))


def test_a_part_that_does_not_parse():
    assert "word/fontTable.xml" in failure_of(rezip(simple_docx(), {"word/fontTable.xml": b"<a><b></a>"}))


# -- names used in the text -------------------------------------------------

@pytest.mark.parametrize("ppr", ['<w:pStyle w:val="Missing"/>',
                                 '<w:pStyle w:val="TableGrid"/>'])       # there, but a table style
def test_an_unknown_paragraph_style(ppr):
    assert "paragraph style" in failure_of(with_ppr(ppr))


def test_an_unknown_character_style_in_a_header():
    what = failure_of(swapped(with_header(), "word/header1.xml", b"<w:r>",
                              b'<w:r><w:rPr><w:rStyle w:val="Missing"/></w:rPr>'))
    assert "character style" in what and "Missing" in what and "word/header1.xml" in what


def test_an_unknown_table_style():
    document = docx.Document()
    document.add_table(1, 1)._tbl.tblPr.insert(0, parse_xml(f'<w:tblStyle {nsdecls("w")} w:val="Missing"/>'))
    assert "table style" in failure_of(saved(document))


def test_a_number_without_its_num():
    assert "w:num 999" in failure_of(with_ppr('<w:numPr><w:numId w:val="999"/></w:numPr>'))


def test_a_num_without_its_definition():
    document = docx.Document()
    p = document.add_paragraph("One")
    p._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 77
    document.part.numbering_part.element.append(parse_xml(
        f'<w:num {nsdecls("w")} w:numId="77"><w:abstractNumId w:val="888"/></w:num>'))
    what = failure_of(saved(document))
    assert "77" in what and "888" in what


def test_a_header_reference_that_does_not_resolve():
    data = with_header()
    document = docx.Document(io.BytesIO(data))
    r_id = document.sections[0]._sectPr.find(qn("w:headerReference")).get(qn("r:id"))
    what = failure_of(swapped(data, MAIN, f'r:id="{r_id}"'.encode(), b'r:id="rId999"'))
    assert "header" in what and "rId999" in what


def test_a_header_reference_that_leads_to_another_kind_of_part():
    data = with_header()
    document = docx.Document(io.BytesIO(data))
    r_id = document.sections[0]._sectPr.find(qn("w:headerReference")).get(qn("r:id"))
    styles = next(r.rId for r in document.part.rels.values() if r.reltype.endswith("/styles"))
    assert "header" in failure_of(swapped(data, MAIN, f'r:id="{r_id}"'.encode(), f'r:id="{styles}"'.encode()))


# -- comments and changes ---------------------------------------------------

@pytest.mark.parametrize("mark", ["commentRangeStart", "commentRangeEnd", "commentReference"])
def test_a_comment_mark_without_its_comment(mark):
    what = failure_of(swapped(marked_docx(), MAIN, f'<w:{mark} w:id="0"'.encode(), f'<w:{mark} w:id="7"'.encode()))
    assert "comment 7" in what


def test_a_comment_mark_in_a_file_without_comments():
    data = simple_docx()
    assert "comment 3" in failure_of(swapped(data, MAIN, b"<w:r>", b'<w:commentRangeStart w:id="3"/><w:r>'))


def test_a_repeated_comment_id():
    data = marked_docx()
    comments = parts_of(data)["word/comments.xml"]
    one = comments[comments.index(b"<w:comment "):comments.index(b"</w:comment>") + len(b"</w:comment>")]
    assert "comment id 0" in failure_of(rezip(data, {"word/comments.xml": comments.replace(one, one * 2)}))


def test_a_repeated_change_id():
    assert "tracked change id 101" in failure_of(swapped(marked_docx(), MAIN, b'w:id="102"', b'w:id="101"'))


def test_the_two_copies_of_a_text_box_may_carry_one_change_id():
    ins = '<w:ins w:id="5" w:author="R"><w:r><w:t>x</w:t></w:r></w:ins>'
    run = (f'<w:r {nsdecls("w")} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
           f'<mc:AlternateContent><mc:Choice Requires="wps"><w:p>{ins}</w:p></mc:Choice>'
           f'<mc:Fallback><w:p>{ins}</w:p></mc:Fallback></mc:AlternateContent></w:r>')
    document = docx.Document()
    document.add_paragraph("One")._p.append(parse_xml(run))
    package_check.check(saved(document))


# -- the body and the last look ---------------------------------------------

def test_a_body_that_does_not_end_with_its_section_properties():
    document = docx.Document()
    document.element.body.append(parse_xml(f'<w:p {nsdecls("w")}/>'))
    assert "section properties" in failure_of(saved(document))


def test_a_file_python_docx_cannot_open(monkeypatch):
    def boom(*a, **k):
        raise KeyError("x")
    data = simple_docx()
    monkeypatch.setattr(docx, "Document", boom)
    assert "open" in failure_of(data)


# -- strip_directory_entries ------------------------------------------------

def test_directory_entries_are_taken_out_and_nothing_else_changes():
    good = parts_of(simple_docx())
    names = list(good)
    entries = {"word/": b"", **{n: good[n] for n in names[:3]}, "word/media/": b"", **{n: good[n] for n in names[3:]}}
    out = package_check.strip_directory_entries(zip_with(entries))
    assert list(parts_of(out).items()) == list(good.items())
    package_check.check(out)


def test_a_package_without_directory_entries_comes_back_as_it_is():
    data = simple_docx()
    assert package_check.strip_directory_entries(data) == data


# -- every fault, and the faults a file arrived with -------------------------

W = nsdecls("w")
UNKNOWN_STYLE = f'<w:p {W}><w:pPr><w:pStyle w:val="Missing"/></w:pPr></w:p>'
DANGLING_NUMBER = f'<w:p {W}><w:pPr><w:numPr><w:numId w:val="999"/></w:numPr></w:pPr></w:p>'
NEW_FAULT = f'<w:p {W}><w:pPr><w:pStyle w:val="AlsoMissing"/></w:pPr></w:p>'
STYLE_WHAT = "word/document.xml uses the paragraph style Missing, which the file does not have."
NUMBER_WHAT = "word/document.xml uses the list w:num 999, which the file does not have."
SECTION_WHAT = "The body of word/document.xml does not end with its section properties."


def flawed(*paragraphs: str, section: bool = False) -> bytes:
    document = docx.Document()
    if not section:
        document.element.body.remove(document.element.body[-1])
    for xml in paragraphs:
        document.element.body.insert(0, parse_xml(xml))
    return saved(document)


def test_a_file_that_arrived_with_faults_still_passes_against_itself():
    data = flawed(DANGLING_NUMBER, UNKNOWN_STYLE)
    assert package_check.faults(data) == [STYLE_WHAT, NUMBER_WHAT, SECTION_WHAT]
    package_check.check(data, baseline=data)


def test_one_new_fault_fails_and_is_the_one_named():
    old = flawed(DANGLING_NUMBER, UNKNOWN_STYLE)
    with pytest.raises(CheckFailed) as e:
        package_check.check(flawed(NEW_FAULT, DANGLING_NUMBER, UNKNOWN_STYLE), baseline=old)
    assert "AlsoMissing" in e.value.what
    package_check.check(flawed(UNKNOWN_STYLE), baseline=old)          # a fault that went away is none


@pytest.mark.parametrize("data, what", [
    (flawed(UNKNOWN_STYLE, section=True), STYLE_WHAT), (flawed(DANGLING_NUMBER, section=True), NUMBER_WHAT),
    (flawed(), SECTION_WHAT)], ids=["style", "number", "section"])
def test_without_a_baseline_each_fault_fails(data, what):
    assert failure_of(data) == what and package_check.faults(data) == [what]


def test_the_faults_are_the_same_after_python_docx_saved_the_file():
    data = flawed(DANGLING_NUMBER, UNKNOWN_STYLE)
    header = swapped(with_header(), "word/header1.xml", b"<w:r>", b'<w:r><w:rPr><w:rStyle w:val="Missing"/></w:rPr>')
    for one in (data, header):
        before = package_check.faults(one)
        assert before and package_check.faults(saved(docx.Document(io.BytesIO(one)))) == before


def test_faults_goes_on_after_a_fault_of_the_package():
    data = rezip(flawed(UNKNOWN_STYLE), {"word/": b"", "word/a.xyz": b"1", "word/fontTable.xml": b"<a>",
                                         "word/webSettings.xml": None})
    found = package_check.faults(data)
    for word in ("word/ ", "word/a.xyz", "word/fontTable.xml", "word/webSettings.xml", "Missing", "section"):
        assert any(word in f + " " or word.strip() in f for f in found), word
    assert found == package_check.faults(data) and len(found) == 6


@pytest.mark.parametrize("data", [b"", b"nothing", simple_docx()[:-40]])
def test_what_is_no_zip_has_one_fault(data):
    assert package_check.faults(data) == ["The file is not a sound ZIP archive."]


def test_a_good_file_has_no_faults():
    assert package_check.faults(marked_docx()) == []


def test_an_unused_num_without_its_definition_is_a_fault_too():
    document = docx.Document()
    document.part.numbering_part.element.append(parse_xml(
        f'<w:num {W} w:numId="77"><w:abstractNumId w:val="888"/></w:num>'))
    (what,) = package_check.faults(saved(document))
    assert "77" in what and "888" in what


def test_a_file_that_does_not_open_fails_whatever_the_baseline(monkeypatch):
    def boom(*a, **k):
        raise KeyError("x")
    data = simple_docx()
    monkeypatch.setattr(docx, "Document", boom)
    with pytest.raises(CheckFailed) as e:
        package_check.check(data, baseline=data)
    assert "open" in e.value.what


# -- what a header reference leads to, and ids as numbers --------------------

HEADER_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"


@pytest.mark.parametrize("target", ['Target="styles.xml"', 'Target="footer9.xml"', 'Target="gone.xml"',
                                    'Target="https://example.com/h.xml" TargetMode="External"'],
                         ids=["styles", "footer", "missing", "external"])
def test_a_header_reference_must_lead_to_a_header_part(target):
    document = docx.Document(io.BytesIO(with_header()))
    document.sections[0].footer.paragraphs[0].text = "Foot"
    data = saved(document)
    rels = parts_of(data)[RELS]
    r_id = document.sections[0]._sectPr.find(qn("w:headerReference")).get(qn("r:id"))
    footer = next(r for r in document.part.rels.values() if r.reltype.endswith("/footer")).target_ref
    old = next(piece for piece in rels.split(b"<Relationship ") if f'Id="{r_id}"'.encode() in piece)
    new = f'Id="{r_id}" Type="{HEADER_TYPE}" {target.replace("footer9.xml", footer)}/>'.encode()
    found = package_check.faults(rezip(data, {RELS: rels.replace(old[:old.index(b"/>") + 2], new)}))
    assert any(MAIN in what and f"header ({r_id})" in what for what in found), found


def test_a_footer_reference_must_lead_to_a_footer_part():
    document = docx.Document()
    document.sections[0].footer.paragraphs[0].text = "Foot"
    data = saved(document)
    package_check.check(data)
    root = parts_of(data)["word/footer1.xml"].replace(b"<w:ftr", b"<w:hdr").replace(b"</w:ftr", b"</w:hdr")
    assert "footer (" in failure_of(rezip(data, {"word/footer1.xml": root}))


@pytest.mark.parametrize("number", ["00", "01", "+1"])
def test_list_numbers_are_compared_as_numbers(number):
    package_check.check(with_ppr(f'<w:numPr><w:numId w:val="{number}"/></w:numPr>'))


def test_a_definition_is_found_by_its_number():
    document = docx.Document()
    numbering = document.part.numbering_part.element
    first = numbering.find(qn("w:abstractNum")).get(qn("w:abstractNumId"))
    numbering.append(parse_xml(f'<w:num {W} w:numId="77"><w:abstractNumId w:val="00{first}"/></w:num>'))
    package_check.check(saved(document))


def test_comment_ids_are_compared_as_numbers():
    data = marked_docx()
    package_check.check(swapped(data, MAIN, b'<w:commentReference w:id="0"', b'<w:commentReference w:id="00"'))
    comments = parts_of(data)["word/comments.xml"]
    one = comments[comments.index(b"<w:comment "):comments.index(b"</w:comment>") + len(b"</w:comment>")]
    twice = comments.replace(one, one + one.replace(b'w:id="0"', b'w:id="00"'))
    assert "comment id 0 " in failure_of(rezip(data, {"word/comments.xml": twice}))


def test_change_ids_are_compared_as_numbers_and_other_ids_as_text():
    data = marked_docx()
    assert "tracked change id 101 " in failure_of(swapped(data, MAIN, b'w:id="102"', b'w:id="0101"'))
    package_check.check(swapped(data, MAIN, b'w:id="102"', b'w:id="x101"'))
    package_check.check(swapped(data, MAIN, b'w:id="102"', b'w:id="' + b"9" * 5000 + b'"'))


def test_a_very_long_id_is_compared_in_no_time():
    start = time.perf_counter()
    package_check.check(swapped(marked_docx(), MAIN, b'w:id="102"', b'w:id="' + b"0" * 1_000_000 + b'x"'))
    assert time.perf_counter() - start < 5
