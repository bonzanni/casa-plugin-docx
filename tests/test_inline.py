"""Inline marks: text with marks <-> pieces <-> runs. The centre is the round trip, on generated cases too."""
from __future__ import annotations

import copy
import random
import re
from xml.sax.saxutils import escape

import pytest
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

import inline
from inline import Piece, base_properties, new_runs, normalised, parse, plain, read, to_text
from refusal import Refused

BR, TAB, PAGE, PAGES = Piece("br"), Piece("tab"), Piece("page"), Piece("pages")
NBHY, UNKNOWN = "\u2011", "\ufffd"


def T(text, **marks):
    return Piece("text", text, **marks)


def para(inner=""):
    return parse_xml(f"<w:p {nsdecls('w', 'm', 'r', 'wp', 'w14')}>{inner}</w:p>")


def rd(inner):
    """The reading of a paragraph with this content, as (text with marks, has)."""
    pieces, has = read(para(inner))
    return to_text(pieces), has


def refused_at(text):
    with pytest.raises(Refused) as caught:
        parse(text)
    found = re.search(r"character (\d+)", caught.value.reason)
    assert found, caught.value.reason
    return int(found.group(1)), caught.value.reason


# ---------------------------------------------------------------- parse

@pytest.mark.parametrize("tag, mark", [("b", "b"), ("i", "i"), ("u", "u"), ("mark", "mark")])
def test_parse_each_mark_alone(tag, mark):
    assert parse(f"<{tag}>x</{tag}>") == [T("x", **{mark: True})]
    assert parse(f"a<{tag}>x</{tag}>c") == [T("a"), T("x", **{mark: True}), T("c")]


def test_parse_nested_marks():
    assert parse("<b>a<i>b</i></b>") == [T("a", b=True), T("b", b=True, i=True)]
    assert parse("<mark><u><i><b>x</b></i></u></mark>") == [T("x", b=True, i=True, u=True, mark=True)]
    assert parse("<i>a<b>b<u>c</u>d</b>e</i>") == [
        T("a", i=True), T("b", i=True, b=True), T("c", i=True, b=True, u=True), T("d", i=True, b=True),
        T("e", i=True)]


def test_parse_breaks_tabs_and_fields():
    assert parse("a<br/>b") == [T("a"), BR, T("b")]
    assert parse("a\tb") == [T("a"), TAB, T("b")]
    assert parse("Page <page/> of <pages/>") == [T("Page "), PAGE, T(" of "), PAGES]
    assert parse("<b><br/>\t<page/><pages/></b>") == [
        Piece("br", b=True), Piece("tab", b=True), Piece("page", b=True), Piece("pages", b=True)]


def test_parse_empty_text():
    assert parse("") == []
    assert parse("<b></b>") == []


def test_parse_entities():
    assert parse("&lt;") == [T("<")]
    assert parse("&gt;") == [T(">")]
    assert parse("&amp;") == [T("&")]
    assert parse("a &lt;&gt;&amp; b") == [T("a <>& b")]


@pytest.mark.parametrize("text, said", [
    ("Fennick & Sons", "Fennick & Sons"),
    ("a < b", "a < b"),
    ("a > b", "a > b"),
    ("<x>", "<x>"),
    ("&lt;b>", "<b>"),
    ("&amp;lt;", "&lt;"),
    ("&lt;br/>", "<br/>"),
    ("&amp;amp;", "&amp;"),
    ("<B>x</B>", "<B>x</B>"),
    ("< b>", "< b>"),
    ("<b >", "<b >"),
    ("<br>", "<br>"),
    ("<br />", "<br />"),
    ("<page>", "<page>"),
    ("<pages>", "<pages>"),
    ("</x>", "</x>"),
    ("&LT;", "&LT;"),
    ("&lt", "&lt"),
    ("&nbsp;", "&nbsp;"),
    ("&&lt;", "&<"),
    ("<<b", "<<b"),
    ("x <= y && y >= z", "x <= y && y >= z"),
])
def test_parse_literals(text, said):
    assert parse(text) == [T(said)]


def test_parse_joins_adjacent_text_with_the_same_marks():
    assert parse("a<b></b>b") == [T("ab")]
    assert parse("<b>a</b><b>b</b>") == [T("ab", b=True)]
    assert parse("<b>a<i></i>b</b>") == [T("ab", b=True)]


def test_parse_refuses_a_newline_with_its_position():
    position, reason = refused_at("ab\ncd")
    assert position == 3
    assert "<br/>" in reason
    assert refused_at("abcd\r")[0] == 5


def test_parse_refuses_an_unclosed_mark_with_its_position():
    position, reason = refused_at("ab<b>cd")
    assert position == 3
    assert "<b>" in reason
    assert refused_at("<i>x</i> <mark>y")[0] == 10


def test_parse_refuses_a_closing_mark_never_opened_with_its_position():
    position, reason = refused_at("ab</i>")
    assert position == 3
    assert "</i>" in reason
    assert refused_at("<b>x</b></b>")[0] == 9


def test_parse_refuses_crossed_marks_with_their_position():
    position, reason = refused_at("<b><i></b></i>")
    assert position == 7
    assert "</b>" in reason and "<i>" in reason


def test_parse_refuses_a_mark_opened_twice_with_its_position():
    position, reason = refused_at("<b>a<b>b</b></b>")
    assert position == 5
    assert "<b>" in reason
    assert refused_at("<u><i><u>x</u></i></u>")[0] == 7


def test_parse_refuses_a_character_a_word_file_cannot_hold():
    assert refused_at("ab\x0bcd")[0] == 3
    assert refused_at("\x00")[0] == 1


def test_parse_refusal_is_the_first_problem_from_the_left():
    assert refused_at("</b>\n")[0] == 1
    assert refused_at("<b>\n")[0] == 4


# ---------------------------------------------------------------- to_text, plain, normalised

def test_to_text_opens_marks_in_the_fixed_order():
    assert to_text([T("a", mark=True, u=True, i=True, b=True)]) == "<b><i><u><mark>a</mark></u></i></b>"
    assert to_text([T("a", i=True, mark=True)]) == "<i><mark>a</mark></i>"


def test_to_text_closes_and_reopens_inner_marks_where_needed():
    assert to_text([T("a", b=True, i=True), T("b", b=True)]) == "<b><i>a</i>b</b>"
    assert to_text([T("a", b=True, i=True), T("b", i=True)]) == "<b><i>a</i></b><i>b</i>"
    assert to_text([T("a", b=True), T("b", b=True, mark=True), T("c", b=True, u=True, mark=True)]) == (
        "<b>a<mark>b</mark><u><mark>c</mark></u></b>")
    assert to_text([T("a"), T("b", u=True), T("c")]) == "a<u>b</u>c"


def test_to_text_writes_breaks_tabs_and_fields_with_their_marks():
    assert to_text([T("Page "), PAGE, T(" of "), PAGES]) == "Page <page/> of <pages/>"
    assert to_text([T("a", b=True), Piece("br", b=True), Piece("tab"), T("b")]) == "<b>a<br/></b>\tb"
    assert to_text([Piece("page", i=True)]) == "<i><page/></i>"


@pytest.mark.parametrize("said, text", [
    ("Fennick & Sons", "Fennick & Sons"),
    ("a < b", "a < b"),
    ("<x>", "<x>"),
    ("<b>", "&lt;b>"),
    ("</mark>", "&lt;/mark>"),
    ("<br/>", "&lt;br/>"),
    ("<pages/>", "&lt;pages/>"),
    ("&lt;", "&amp;lt;"),
    ("&amp;", "&amp;amp;"),
    ("&gt;", "&amp;gt;"),
    ("&<", "&<"),
    ("&&lt;", "&&amp;lt;"),
    ("<<b>", "<&lt;b>"),
    ("&<b>", "&&lt;b>"),
    ("&lt", "&lt"),
])
def test_to_text_escapes_only_what_would_read_as_something_else(said, text):
    assert to_text([T(said)]) == text
    assert parse(text) == [T(said)]


def test_to_text_joins_adjacent_text_first():
    # "<" and "b>" are one text once joined, and that text reads as a tag
    assert to_text([T("<"), T("b>")]) == "&lt;b>"
    assert to_text([T("&"), T("lt;")]) == "&amp;lt;"
    assert to_text([T("<", b=True), T("b>")]) == "<b><</b>b>"


def test_normalised_joins_adjacent_text_with_equal_marks_only():
    assert normalised([T("a"), T("b"), T("c", b=True), T("d", b=True), BR, T("e"), TAB, TAB, T("f")]) == [
        T("ab"), T("cd", b=True), BR, T("e"), TAB, TAB, T("f")]
    assert normalised([]) == []


def test_plain_is_the_text_without_marks():
    assert plain([T("Page ", b=True), PAGE, T(" of "), PAGES, BR, T("a"), TAB, T("<b>")]) == "Page  of \na\t<b>"
    assert plain([]) == ""


# ---------------------------------------------------------------- generated round trips

TOKENS = ["<", ">", "&", "b", "/", ";", "lt", "amp", "gt", "<b>", "</b>", "<br/>", "&lt;", "&amp;", "&gt;",
          "<i>", "</i>", "<u>", "</u>", "<mark>", "</mark>", "<page/>", "<pages/>", "page", "mark", "i", "u",
          " ", " ", "a", "x", "é", "Fennick", NBHY]
MARKS = ("b", "i", "u", "mark")


def random_marks(rng):
    return {m: rng.random() < 0.35 for m in MARKS}


def random_pieces(rng):
    pieces, marks = [], random_marks(rng)
    for _ in range(rng.randint(0, 9)):
        if rng.random() < 0.5:
            marks = random_marks(rng)
        kind = rng.choices(["text", "br", "tab", "page", "pages"], weights=[7, 1, 1, 1, 1])[0]
        if kind == "text":
            pieces.append(T("".join(rng.choice(TOKENS) for _ in range(rng.randint(1, 5))), **marks))
        else:
            pieces.append(Piece(kind, **marks))
    return pieces


def test_round_trip_of_generated_pieces():
    rng = random.Random(20261225)
    for _ in range(4000):
        pieces = random_pieces(rng)
        text = to_text(pieces)
        assert parse(text) == normalised(pieces), (pieces, text)
        assert to_text(parse(text)) == text


def test_round_trip_of_generated_texts():
    rng = random.Random(4242)
    parsed = 0
    for _ in range(6000):
        s = "".join(rng.choice(TOKENS + ["\t"]) for _ in range(rng.randint(0, 10)))
        try:
            pieces = parse(s)
        except Refused:
            continue
        parsed += 1
        assert pieces == normalised(pieces), s
        assert all(p.text for p in pieces if p.kind == "text"), s
        assert parse(to_text(pieces)) == pieces, (s, to_text(pieces))
    assert parsed > 1500


def test_round_trip_of_single_marked_texts():
    # every token alone and every pair, plain: the smallest cases where an escape can go wrong
    for first in TOKENS:
        for second in [""] + TOKENS:
            assert parse(to_text([T(first + second)])) == [T(first + second)]


def test_xml_round_trip_of_generated_pieces():
    rng = random.Random(777)
    for _ in range(3000):
        pieces = random_pieces(rng)
        p = para()
        for r in new_runs(pieces, None):
            p.append(r)
        assert read(p) == (normalised(pieces), []), pieces


def test_xml_round_trip_survives_serialising():
    pieces = [T(" Fennick  & Sons ", b=True), TAB, T("<b>"), BR, Piece("page", u=True), T(" "), PAGES]
    p = para()
    for r in new_runs(pieces, None):
        p.append(r)
    again = parse_xml(p.xml)
    assert read(again) == (pieces, [])


# ---------------------------------------------------------------- new_runs

def children(el):
    return [c.tag for c in el]


def test_new_runs_text_run():
    (r,) = new_runs([T("abc")], None)
    assert r.tag == qn("w:r")
    assert children(r) == [qn("w:t")]
    assert r[0].text == "abc"
    assert r[0].get(qn("xml:space")) is None


@pytest.mark.parametrize("text", [" abc", "abc ", " ", " a b "])
def test_new_runs_preserves_outer_spaces(text):
    (r,) = new_runs([T(text)], None)
    assert r[0].get(qn("xml:space")) == "preserve"
    assert r[0].text == text


def test_new_runs_marks_in_schema_order():
    (r,) = new_runs([T("x", b=True, i=True, u=True, mark=True)], None)
    assert children(r) == [qn("w:rPr"), qn("w:t")]
    rpr = r[0]
    assert children(rpr) == [qn("w:b"), qn("w:i"), qn("w:highlight"), qn("w:u")]
    assert rpr.find(qn("w:u")).get(qn("w:val")) == "single"
    assert rpr.find(qn("w:highlight")).get(qn("w:val")) == "yellow"
    assert rpr.find(qn("w:b")).get(qn("w:val")) is None


def test_new_runs_break_and_tab():
    br, tab = new_runs([Piece("br", i=True), TAB], None)
    assert children(br) == [qn("w:rPr"), qn("w:br")]
    assert children(br[0]) == [qn("w:i")]
    assert br[1].get(qn("w:type")) is None
    assert children(tab) == [qn("w:tab")]


@pytest.mark.parametrize("kind, instruction", [("page", " PAGE "), ("pages", " NUMPAGES ")])
def test_new_runs_field_is_a_complex_field_with_a_cached_result(kind, instruction):
    runs = new_runs([Piece(kind, b=True)], None)
    assert len(runs) == 5
    assert all(children(r[0]) == [qn("w:b")] for r in runs)
    begin, instr, separate, result, end = (r[1] for r in runs)
    assert [begin.tag, begin.get(qn("w:fldCharType"))] == [qn("w:fldChar"), "begin"]
    assert [instr.tag, instr.text, instr.get(qn("xml:space"))] == [qn("w:instrText"), instruction, "preserve"]
    assert [separate.tag, separate.get(qn("w:fldCharType"))] == [qn("w:fldChar"), "separate"]
    assert [result.tag, result.text] == [qn("w:t"), "1"]
    assert [end.tag, end.get(qn("w:fldCharType"))] == [qn("w:fldChar"), "end"]


BASE = ('<w:rPr {ns}><w:rStyle w:val="Strong"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'
        '<w:color w:val="1F3864"/><w:sz w:val="28"/><w:lang w:val="en-GB"/></w:rPr>')


def test_new_runs_copies_the_base_properties_and_adds_marks_in_schema_order():
    base = parse_xml(BASE.format(ns=nsdecls("w")))
    plain_run, marked = new_runs([T("a"), T("b", b=True, i=True, u=True, mark=True)], base)
    assert children(plain_run[0]) == [qn("w:rStyle"), qn("w:rFonts"), qn("w:color"), qn("w:sz"), qn("w:lang")]
    assert children(marked[0]) == [
        qn("w:rStyle"), qn("w:rFonts"), qn("w:b"), qn("w:i"), qn("w:color"), qn("w:sz"), qn("w:highlight"),
        qn("w:u"), qn("w:lang")]
    assert plain_run[0] is not base and marked[0] is not base
    assert children(base) == [qn("w:rStyle"), qn("w:rFonts"), qn("w:color"), qn("w:sz"), qn("w:lang")]
    assert base.getparent() is None


def test_new_runs_puts_marks_before_properties_outside_the_schema_list():
    base = parse_xml(f'<w:rPr {nsdecls("w", "w14")}><w:sz w:val="20"/><w14:ligatures w14:val="none"/></w:rPr>')
    (r,) = new_runs([T("a", u=True)], base)
    assert children(r[0]) == [qn("w:sz"), qn("w:u"), qn("w14:ligatures")]


def test_new_runs_of_nothing():
    assert new_runs([], None) == []


# ---------------------------------------------------------------- read: what a run holds

def test_read_text_and_joined_runs():
    assert rd("<w:r><w:t>Hello</w:t></w:r>") == ("Hello", [])
    pieces, has = read(para('<w:r><w:t xml:space="preserve">Hello </w:t></w:r><w:r><w:t>world</w:t></w:r>'))
    assert (pieces, has) == ([T("Hello world")], [])
    assert read(para()) == ([], [])
    assert read(para("<w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:t/></w:r>")) == ([], [])


def test_read_literal_text_is_escaped_in_the_text():
    assert rd("<w:r><w:t>&lt;b&gt; &amp;lt; a &lt; b</w:t></w:r>") == ("&lt;b> &amp;lt; a < b", [])


def test_read_tab_and_line_breaks():
    assert read(para("<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>")) == ([T("a"), TAB, T("b")], [])
    assert read(para("<w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r>")) == ([T("a"), BR, T("b")], [])
    assert read(para('<w:r><w:t>a</w:t><w:br w:type="textWrapping"/><w:t>b</w:t></w:r>')) == (
        [T("a"), BR, T("b")], [])


def test_read_what_the_writer_never_writes_is_read_and_announced_as_other():
    assert read(para("<w:r><w:t>a</w:t><w:cr/><w:t>b</w:t></w:r>")) == ([T("a"), BR, T("b")], ["other"])
    assert read(para('<w:r><w:t>a</w:t><w:br w:type="textWrapping" w:clear="all"/><w:t>b</w:t></w:r>')) == (
        [T("a"), BR, T("b")], ["other"])
    assert read(para("<w:r><w:t>non</w:t><w:noBreakHyphen/><w:t>stop</w:t></w:r>")) == (
        [T(f"non{NBHY}stop")], ["other"])
    assert read(para("<w:r><w:t>co</w:t><w:softHyphen/><w:t>op</w:t></w:r>")) == ([T("coop")], ["other"])
    assert read(para('<w:r><w:t>a</w:t><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>')) == (
        [T(f"a{UNKNOWN}")], ["other"])
    assert read(para('<w:r><w:t>a</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>'
                     '<w:t>b</w:t></w:r>')) == ([T("a"), TAB, T("b")], ["other"])
    assert read(para('<w:r><w:t xml:space="preserve">a&#9;b&#10;c</w:t></w:r>')) == (
        [T("a"), TAB, T("b c")], ["other"])


@pytest.mark.parametrize("kind", ["page", "column"])
def test_read_page_and_column_break(kind):
    assert read(para(f'<w:r><w:t>a</w:t><w:br w:type="{kind}"/><w:t>b</w:t></w:r>')) == (
        [T("ab")], ["page_break"])
    assert read(para(f'<w:r><w:br w:type="{kind}"/></w:r>')) == ([], ["page_break"])


def test_read_rendered_page_break_and_revision_ids_are_nothing():
    assert read(para('<w:r w:rsidR="00AB12CD" w:rsidRPr="00AB12CE"><w:t>co</w:t><w:lastRenderedPageBreak/>'
                     '<w:t>op</w:t></w:r>')) == ([T("coop")], [])


TEXT_BOX = ("<w:drawing><wp:inline><w:txbxContent><w:p><w:r><w:t>in the box</w:t></w:r></w:p>"
            "</w:txbxContent></wp:inline></w:drawing>")


@pytest.mark.parametrize("held", ["<w:drawing/>", "<w:pict/>", "<w:object/>", TEXT_BOX])
def test_read_image(held):
    assert read(para(f"<w:r><w:t>a</w:t></w:r><w:r>{held}</w:r><w:r><w:t>b</w:t></w:r>")) == (
        [T("ab")], ["image"])


def test_read_image_inside_alternate_content():
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    inner = (f"<w:r><w:t>a</w:t></w:r><w:r><mc:AlternateContent {mc}><mc:Choice>{TEXT_BOX}</mc:Choice>"
             f"<mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>")
    assert read(para(inner)) == ([T("a")], ["image"])


@pytest.mark.parametrize("ref", ['<w:footnoteReference w:id="2"/>', '<w:endnoteReference w:id="2"/>'])
def test_read_footnote_reference(ref):
    assert read(para(f"<w:r><w:t>a</w:t></w:r><w:r>{ref}</w:r>")) == ([T("a")], ["footnote"])


def test_read_comment_marks():
    assert read(para('<w:r><w:t>a</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r>')) == (
        [T("a")], ["comment"])
    assert read(para('<w:commentRangeStart w:id="1"/><w:r><w:t>a</w:t></w:r>')) == ([T("a")], ["comment"])
    assert read(para('<w:r><w:t>a</w:t></w:r><w:commentRangeEnd w:id="1"/>')) == ([T("a")], ["comment"])


def test_read_deleted_and_instruction_text_outside_their_place_is_not_text_and_is_announced():
    assert read(para("<w:r><w:t>a</w:t><w:delText>gone</w:delText><w:instrText> PAGE </w:instrText>"
                     "<w:delInstrText> DATE </w:delInstrText></w:r>")) == ([T("a")], ["other"])


def test_read_what_holds_nothing():
    inner = ('<w:bookmarkStart w:id="1" w:name="clause"/><w:r><w:t>a</w:t></w:r><w:bookmarkEnd w:id="1"/>'
             '<w:proofErr w:type="spellStart"/><w:r><w:t>b</w:t></w:r><w:proofErr w:type="spellEnd"/>'
             '<w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t>c</w:t></w:r><w:permEnd w:id="5"/>')
    assert read(para(inner)) == ([T("abc")], [])


@pytest.mark.parametrize("math", ["<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
                                  "<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>"])
def test_read_equation(math):
    assert read(para(f"<w:r><w:t>a</w:t></w:r>{math}")) == ([T("a")], ["other"])


def test_read_white_space_in_text_as_word_shows_it():
    # each of these was put to Word (tests/word/harness.py, 2026-12-26); the texts are what it showed
    assert read(para("<w:r><w:t>[</w:t></w:r><w:r><w:t> a b </w:t></w:r><w:r><w:t>]</w:t></w:r>")) == (
        [T("[a b]")], [])
    assert read(para('<w:r><w:t xml:space="preserve"> a b </w:t></w:r>')) == ([T(" a b ")], [])
    assert read(para("<w:r><w:t>[</w:t></w:r><w:r><w:t> </w:t></w:r><w:r><w:t>]</w:t></w:r>")) == ([T("[]")], [])
    assert read(para('<w:r><w:t xml:space="preserve">a&#10;b</w:t></w:r>')) == ([T("a b")], ["other"])
    assert read(para('<w:r><w:t xml:space="preserve">a&#13;b</w:t></w:r>')) == ([T("a b")], ["other"])
    assert read(para('<w:r><w:t xml:space="preserve">a&#9;b</w:t></w:r>')) == ([T("a"), TAB, T("b")], ["other"])
    assert read(para("<w:r><w:t>a&#9;b</w:t></w:r>")) == ([T("a b")], [])
    assert read(para("<w:r><w:t>[&#9; a &#9;]</w:t></w:r>")) == ([T("[  a  ]")], [])
    assert read(para("<w:r><w:t>[</w:t></w:r><w:r><w:t>&#9;a&#9;</w:t></w:r><w:r><w:t>]</w:t></w:r>")) == (
        [T("[a]")], [])



# ---------------------------------------------------------------- read: marks

@pytest.mark.parametrize("rpr, marks", [
    ("<w:b/>", {"b": True}),
    ('<w:b w:val="1"/>', {"b": True}),
    ('<w:b w:val="true"/>', {"b": True}),
    ('<w:b w:val="on"/>', {"b": True}),
    ("<w:i/>", {"i": True}),
    ('<w:u w:val="single"/>', {"u": True}),
    ('<w:highlight w:val="yellow"/>', {"mark": True}),
    ('<w:b/><w:i/><w:highlight w:val="yellow"/><w:u w:val="single"/>',
     {"b": True, "i": True, "u": True, "mark": True}),
    ("<w:b/><w:bCs/>", {"b": True}),
    ('<w:b w:val="true"/><w:bCs w:val="1"/><w:i/><w:iCs/>', {"b": True, "i": True}),
])
def test_read_marks_that_are_on(rpr, marks):
    assert read(para(f"<w:r><w:rPr>{rpr}</w:rPr><w:t>x</w:t><w:tab/></w:r>")) == (
        [T("x", **marks), Piece("tab", **marks)], [])


@pytest.mark.parametrize("rpr", [
    '<w:b w:val="0"/>', '<w:b w:val="false"/>', '<w:i w:val="0"/>', '<w:i w:val="off"/>',
    '<w:u w:val="double"/>', '<w:u w:val="dotted"/>', '<w:u w:val="none"/>', '<w:u w:color="FF0000"/>',
    '<w:highlight w:val="green"/>', '<w:highlight w:val="none"/>', '<w:highlight/>',
    '<w:u w:val="single" w:color="FF0000"/>', '<w:u w:val="single" w:themeColor="accent1"/>',
    "<w:bCs/>", "<w:iCs/>", '<w:bCs w:val="0"/>', '<w:b w:val="0"/><w:bCs/>',
])
def test_read_what_is_not_a_mark_is_formatting(rpr):
    assert read(para(f"<w:r><w:rPr>{rpr}</w:rPr><w:t>x</w:t></w:r>")) == ([T("x")], ["formatting"])


def test_read_a_mark_whose_complex_script_twin_does_not_follow_is_formatting():
    assert read(para('<w:r><w:rPr><w:b/><w:bCs w:val="0"/></w:rPr><w:t>x</w:t></w:r>')) == (
        [T("x", b=True)], ["formatting"])
    assert read(para('<w:r><w:rPr><w:i/><w:iCs w:val="false"/></w:rPr><w:t>x</w:t></w:r>')) == (
        [T("x", i=True)], ["formatting"])


def test_read_explicit_bold_off_in_one_run():
    inner = ('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Heading </w:t></w:r>'
             '<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>not bold</w:t></w:r>')
    assert rd(inner) == ("<b>Heading </b>not bold", ["formatting"])


def test_read_marks_of_the_style_are_not_marks():
    assert rd('<w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>x</w:t></w:r>') == ("x", [])


# ---------------------------------------------------------------- read: formatting

def run(text, rpr=""):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


ARIAL, TIMES = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>', '<w:rFonts w:ascii="Times" w:hAnsi="Times"/>'


def test_read_runs_with_different_fonts():
    assert rd(run("a", ARIAL) + run("b", TIMES)) == ("ab", ["formatting"])
    assert rd(run("a", ARIAL) + run("b", ARIAL)) == ("ab", [])
    assert rd(run("a", ARIAL) + "<w:r><w:t>b</w:t></w:r>") == ("ab", ["formatting"])
    assert rd(run("a", ARIAL) + "<w:r><w:rPr>" + ARIAL + "</w:rPr><w:tab/></w:r>" + run("b", TIMES)) == (
        "a\tb", ["formatting"])


def test_read_runs_that_differ_only_in_marks_and_ignored_properties():
    inner = (run("a", ARIAL + "<w:b/><w:bCs/>")
             + run("b", ARIAL + '<w:i/><w:iCs/><w:u w:val="single"/>')
             + run("c", ARIAL + '<w:noProof/><w:highlight w:val="yellow"/><w:rtl/><w:lang w:val="nl-NL"/>')
             + run("d", ARIAL + '<w:rPrChange w:id="3" w:author="Clara" w:date="2026-12-25T10:00:00Z">'
                               '<w:rPr><w:rFonts w:ascii="Times"/></w:rPr></w:rPrChange>'))
    assert rd(inner) == ("<b>a</b><i><u>b</u></i><mark>c</mark>d", ["change"])


def test_read_an_absent_properties_element_equals_an_empty_one():
    assert rd("<w:r><w:rPr/><w:t>a</w:t></w:r><w:r><w:t>b</w:t></w:r>"
              "<w:r><w:rPr><w:b/></w:rPr><w:t>c</w:t></w:r>") == ("ab<b>c</b>", [])


def test_read_runs_that_are_not_read_do_not_count_as_formatting():
    deleted = f'<w:del w:id="1" w:author="Clara"><w:r><w:rPr>{TIMES}</w:rPr><w:delText>x</w:delText></w:r></w:del>'
    assert rd(run("a", ARIAL) + deleted) == ("a", ["change"])
    assert rd(run("a", ARIAL) + f"<w:r><w:rPr>{TIMES}</w:rPr><w:drawing/></w:r>") == ("a", ["image"])
    assert rd(run("a", ARIAL) + '<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:commentReference w:id="1"/></w:r>') == (
        "a", ["comment"])


def test_read_counts_the_first_run_because_its_properties_are_what_a_rewrite_gives():
    # the first run is not read, but base_properties takes the new runs' look from it
    assert rd(f"<w:r><w:rPr>{TIMES}</w:rPr></w:r>" + run("a", ARIAL)) == ("a", ["formatting"])
    assert rd(f"<w:r><w:rPr>{TIMES}</w:rPr><w:drawing/></w:r>" + run("a", ARIAL)) == ("a", ["image", "formatting"])
    assert rd(fld("begin", TIMES) + instr(" DATE ", TIMES) + fld("separate", TIMES) + run("today", ARIAL)
              + fld("end", TIMES)) == ("today", ["field", "formatting"])
    assert rd(f"<w:r><w:rPr>{ARIAL}<w:b/></w:rPr></w:r>" + run("a", ARIAL)) == ("a", [])
    assert rd(f"<w:r><w:rPr>{TIMES}</w:rPr><w:drawing/></w:r>") == ("", ["image"])


def test_read_compares_properties_that_cannot_be_canonicalised():
    odd = '<w:color xmlns:z="relative" w:val="ABCDEF"/>'
    assert rd(run("a", odd) + run("b", odd)) == ("ab", [])
    assert rd(run("a", odd) + run("b", '<w:color w:val="ABCDEF"/>')) == ("ab", [])
    assert rd(run("a", odd) + run("b", '<w:color w:val="000000"/>')) == ("ab", ["formatting"])


def test_read_compares_properties_by_what_they_say_not_how_they_are_written():
    fonts = '<w:rFonts w:hAnsi="Arial" w:ascii="Arial"></w:rFonts>'
    assert rd(run("a", ARIAL) + run("b", fonts)) == ("ab", [])
    fill = '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="{}"/></w14:solidFill></w14:textFill>'
    assert rd(run("a", fill.format("FF0000")) + run("b", fill.format("FF0000"))) == ("ab", [])
    assert rd(run("a", fill.format("FF0000")) + run("b", fill.format("00FF00"))) == ("ab", ["formatting"])
    assert rd(run("a", '<w:sz w:val="20"/>') + run("b", '<w:szCs w:val="20"/>')) == ("ab", ["formatting"])


def test_read_text_and_instructions_through_comments():
    assert rd("<w:r><w:t>A<!--note-->B<?pi x?>C</w:t></w:r>") == ("ABC", [])
    roman = (fld("begin") + r"<w:r><w:instrText>PAGE<!--x--> \* roman</w:instrText></w:r>" + fld("separate")
             + run("iv") + fld("end"))
    assert rd(roman) == ("iv", ["field"])
    split = fld("begin") + "<w:r><w:instrText> PA<!--x-->GE </w:instrText></w:r>" + fld("separate") + run("4") + fld(
        "end")
    assert rd(split) == ("<page/>", [])


NOT_ELEMENTS = ["<!--note-->", "<?pi note?>"]


@pytest.mark.parametrize("node", NOT_ELEMENTS)
def test_read_passes_over_comments_and_processing_instructions(node):
    p = para(f"{node}<w:r>{node}<w:rPr>{node}{ARIAL}{node}<w:b/>{node}</w:rPr>{node}<w:t>x</w:t>{node}</w:r>{node}"
             + run("y", ARIAL) + f"<w:ins w:id='1' w:author='Clara'>{node}{run('z', ARIAL)}</w:ins>"
             + f"<w:r><w:rPr>{ARIAL}</w:rPr><w:fldChar w:fldCharType='begin'/>{node}</w:r>" + instr(" PAGE ", ARIAL)
             + fld("end", ARIAL))
    assert read(p) == ([T("x", b=True), T("yz"), PAGE], ["change"])
    assert children(base_properties(p)) == [qn("w:rFonts")]
    assert base_properties(para(f"<w:r><w:rPr>{node}</w:rPr><w:t>x</w:t></w:r>")) is None
    assert read(para(f"<w:r><w:rPr>{node}</w:rPr><w:t>x</w:t></w:r><w:r><w:t>y</w:t></w:r>")) == ([T("xy")], [])


@pytest.mark.parametrize("node", NOT_ELEMENTS)
def test_new_runs_passes_over_comments_and_processing_instructions(node):
    base = parse_xml(f'<w:rPr {nsdecls("w")}>{node}<w:rFonts w:ascii="Arial"/>{node}<w:sz w:val="20"/>{node}</w:rPr>')
    (r,) = new_runs([T("z", b=True, u=True)], base)
    assert [c.tag for c in r[0] if isinstance(c.tag, str)] == [qn("w:rFonts"), qn("w:b"), qn("w:sz"), qn("w:u")]
    only = parse_xml(f'<w:rPr {nsdecls("w")}>{node}</w:rPr>')
    assert children(new_runs([T("z")], only)[0]) == [qn("w:t")]
    p = para()
    for made in new_runs([T("z", b=True, u=True), T("y")], base):
        p.append(made)
    assert read(p) == ([T("z", b=True, u=True), T("y")], [])


def test_read_does_not_report_the_paragraph_mark():
    inner = ('<w:pPr><w:rPr><w:ins w:id="1" w:author="Clara"/><w:b w:val="0"/>'
             '<w:rFonts w:ascii="Times"/></w:rPr></w:pPr>' + run("a", ARIAL))
    assert rd(inner) == ("a", [])


# ---------------------------------------------------------------- read: tracked changes, links, wrappers

def test_read_runs_split_across_insertions_and_deletions():
    inner = ('<w:r><w:t xml:space="preserve">The fee is </w:t></w:r>'
             '<w:del w:id="1" w:author="Clara"><w:r><w:delText>100</w:delText></w:r>'
             '<w:r><w:t>never text</w:t><w:tab/></w:r></w:del>'
             '<w:ins w:id="2" w:author="Clara"><w:r><w:rPr><w:b/></w:rPr><w:t>250</w:t></w:r></w:ins>'
             '<w:r><w:t xml:space="preserve"> euro.</w:t></w:r>')
    assert rd(inner) == ("The fee is <b>250</b> euro.", ["change"])


def test_read_conflict_revisions_as_insertion_and_deletion():
    # Word's co-authoring conflicts: accepted, theirs comes in and mine goes
    inner = (run("kept ") + f'<w14:conflictIns w:id="1" w:author="Clara">{run("theirs")}</w14:conflictIns>'
             + '<w14:conflictDel w:id="2" w:author="Clara"><w:r><w:delText>mine</w:delText></w:r>'
               f'{run("never text", TIMES)}</w14:conflictDel>')
    assert rd(inner) == ("kept theirs", ["change"])
    gone_first = (f'<w14:conflictDel w:id="2" w:author="Clara">{run("mine", TIMES)}</w14:conflictDel>'
                  f'<w14:conflictIns w:id="1" w:author="Clara">{run("theirs", ARIAL)}</w14:conflictIns>')
    assert rd(gone_first) == ("theirs", ["change"])
    assert base_properties(para(gone_first)).find(qn("w:rFonts")).get(qn("w:ascii")) == "Arial"


def test_read_moves_as_insertion_and_deletion():
    inner = ('<w:moveFrom w:id="1" w:author="Clara"><w:r><w:t>moved</w:t></w:r></w:moveFrom>'
             '<w:r><w:t xml:space="preserve">stays </w:t></w:r>'
             '<w:moveTo w:id="2" w:author="Clara"><w:r><w:t>moved</w:t></w:r></w:moveTo>')
    assert rd(inner) == ("stays moved", ["change"])


def test_read_hyperlink_as_text():
    inner = ('<w:r><w:t xml:space="preserve">See </w:t></w:r>'
             '<w:hyperlink r:id="rId7"><w:r><w:t>the site</w:t></w:r></w:hyperlink>'
             '<w:r><w:t>.</w:t></w:r>')
    assert rd(inner) == ("See the site.", ["link"])
    styled = inner.replace("<w:r><w:t>the site", '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the site')
    assert rd(styled) == ("See the site.", ["link", "formatting"])


@pytest.mark.parametrize("wrapper", [
    '<w:smartTag w:uri="urn:x" w:element="place"><w:smartTagPr><w:attr w:name="a" w:val="b"/></w:smartTagPr>{}'
    '</w:smartTag>',
    '<w:sdt><w:sdtPr><w:alias w:val="Party"/></w:sdtPr><w:sdtEndPr/><w:sdtContent>{}</w:sdtContent></w:sdt>',
    '<w:customXml w:uri="urn:x" w:element="party"><w:customXmlPr/>{}</w:customXml>',
    '<w:bdo w:val="ltr">{}</w:bdo>',
    '<w:dir w:val="ltr">{}</w:dir>',
])
def test_read_looks_through_wrappers(wrapper):
    inner = ('<w:r><w:t xml:space="preserve">To </w:t></w:r>'
             + wrapper.format('<w:r><w:rPr><w:i/></w:rPr><w:t>Quarrow</w:t></w:r>')
             + '<w:r><w:t>.</w:t></w:r>')
    assert rd(inner) == ("To <i>Quarrow</i>.", ["other"])


def test_read_what_it_does_not_know_is_announced():
    assert rd('<w:r><w:t>a</w:t></w:r><w:subDoc r:id="rId3"/>') == ("a", ["other"])
    assert rd('<w:r><w:t>a</w:t><w:ruby><w:rt><w:r><w:t>x</w:t></w:r></w:rt></w:ruby></w:r>') == ("a", ["other"])
    assert rd('<w:r><w:t>a</w:t><w:pgNum/></w:r>') == ("a", ["other"])
    assert rd('<w:moveFromRangeStart w:id="1" w:name="move1"/><w:r><w:t>a</w:t></w:r>'
              '<w:moveToRangeEnd w:id="2"/>') == ("a", ["change"])


# ---------------------------------------------------------------- read: fields

def fld(kind, rpr=""):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="{kind}"/></w:r>'


def instr(code, rpr=""):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:instrText xml:space="preserve">{code}</w:instrText></w:r>'


def complex_field(code, result="1", rpr=""):
    return fld("begin", rpr) + instr(code, rpr) + fld("separate", rpr) + run(result, rpr) + fld("end", rpr)


@pytest.mark.parametrize("code, piece", [
    (" PAGE ", PAGE), ("PAGE", PAGE), (" page ", PAGE), (r" PAGE  \* MERGEFORMAT ", PAGE),
    (r" Page \*MergeFormat ", PAGE), (" NUMPAGES ", PAGES), (r" NumPages \* mergeformat ", PAGES),
])
def test_read_complex_page_field_with_a_cached_result(code, piece):
    inner = run("Page ") + complex_field(code, "17") + run(".")
    assert read(para(inner)) == ([T("Page "), piece, T(".")], [])


@pytest.mark.parametrize("code", [
    r" PAGE \* Arabic ", r" PAGE \* roman \* MERGEFORMAT ", r" NUMPAGES \* Arabic ", r" PAGE\* MERGEFORMAT ",
    r" PAGE \# 00 ", " PAGE x ", " PAGES ", r" \* MERGEFORMAT ", " PAGEREF _Toc1 ", " SECTIONPAGES ",
])
def test_read_page_field_with_any_other_switch_is_a_field_read_as_text(code):
    assert rd(run("Page ") + complex_field(code, "xvii") + run(".")) == ("Page xvii.", ["field"])
    simple = f'<w:fldSimple w:instr="{code}"><w:r><w:t>xvii</w:t></w:r></w:fldSimple>'
    assert rd(run("Page ") + simple + run(".")) == ("Page xvii.", ["field"])


def with_more(kind, more='w:fldLock="true"', held=""):
    return f'<w:r><w:fldChar w:fldCharType="{kind}" {more}>{held}</w:fldChar></w:r>'


@pytest.mark.parametrize("field", [
    '<w:fldSimple w:instr=" PAGE " w:fldLock="true"><w:r><w:t>4</w:t></w:r></w:fldSimple>',
    '<w:fldSimple w:instr=" PAGE " w:dirty="true"><w:r><w:t>4</w:t></w:r></w:fldSimple>',
    '<w:fldSimple w:instr=" PAGE "><w:fldData>AAAA</w:fldData><w:r><w:t>4</w:t></w:r></w:fldSimple>',
    with_more("begin") + instr(" PAGE ") + fld("separate") + run("4") + fld("end"),
    fld("begin") + instr(" PAGE ") + with_more("separate", 'w:dirty="true"') + run("4") + fld("end"),
    fld("begin") + instr(" PAGE ") + fld("separate") + run("4") + with_more("end"),
    with_more("begin", "", "<w:fldData>AAAA</w:fldData>") + instr(" PAGE ") + fld("separate") + run("4") + fld("end"),
])
def test_read_page_field_in_another_shape_than_the_writers_is_a_field_read_as_text(field):
    # locked, it would be written back unlocked
    assert rd(run("p. ") + field) == ("p. 4", ["field"])


NUMPAGES_SIMPLE = '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple>'


@pytest.mark.parametrize("field", [
    fld("begin") + instr(" PAGE ") + fld("separate") + run("3") + complex_field(" NUMPAGES ", "9") + fld("end"),
    fld("begin") + instr(" PAGE ") + fld("separate") + run("3") + NUMPAGES_SIMPLE + fld("end"),
    '<w:fldSimple w:instr=" PAGE ">' + run("3") + complex_field(" NUMPAGES ", "9") + "</w:fldSimple>",
    '<w:fldSimple w:instr=" PAGE ">' + run("3") + NUMPAGES_SIMPLE + "</w:fldSimple>",
])
def test_read_page_field_that_holds_another_field_is_a_field_read_as_text(field):
    assert rd(run("a") + field + run("b")) == ("a3<pages/>b", ["field"])


def test_read_page_field_that_holds_another_field_in_its_instruction():
    inner = (fld("begin") + instr(" PAGE ") + complex_field(" DATE ", "today") + fld("separate") + run("3")
             + fld("end"))
    assert rd(inner) == ("3", ["field"])


def test_read_complex_page_field_has_the_marks_of_its_begin_run():
    assert rd(run("p. ") + complex_field(" PAGE ", "3", "<w:b/>")) == ("p. <b><page/></b>", [])


def test_read_complex_page_field_without_a_result_or_in_one_run():
    assert rd(fld("begin") + instr(" PAGE ") + fld("end")) == ("<page/>", [])
    one_run = ('<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> NUMPAGES </w:instrText>'
               '<w:fldChar w:fldCharType="separate"/><w:t>9</w:t><w:fldChar w:fldCharType="end"/></w:r>')
    assert rd(run("of ") + one_run) == ("of <pages/>", [])


def test_read_complex_page_field_whose_instruction_is_split_over_runs():
    inner = fld("begin") + instr(" PA") + instr("GE ") + fld("separate") + run("4") + fld("end")
    assert rd(inner) == ("<page/>", [])


def test_read_complex_page_field_whose_runs_look_different_is_formatting():
    mixed_marks = fld("begin") + instr(" PAGE ") + fld("separate") + run("4", "<w:b/>") + fld("end")
    assert rd(mixed_marks) == ("<page/>", ["formatting"])
    mixed_font = fld("begin", ARIAL) + instr(" PAGE ", ARIAL) + fld("separate", ARIAL) + run("4", TIMES) + fld(
        "end", ARIAL)
    assert rd(mixed_font) == ("<page/>", ["formatting"])
    no_proof = fld("begin") + instr(" PAGE ") + fld("separate") + run("4", "<w:noProof/>") + fld("end")
    assert rd(no_proof) == ("<page/>", [])


def test_read_other_complex_field_gives_its_result_as_text():
    inner = run("See clause ") + complex_field(r" REF _Ref123 \r \h ", "4.2") + run(".")
    assert rd(inner) == ("See clause 4.2.", ["field"])
    assert rd(complex_field(' DATE \\@ "d MMMM yyyy" ', "25 December 2026", "<w:i/>")) == (
        "<i>25 December 2026</i>", ["field"])


def test_read_field_nested_in_an_instruction():
    # { IF { PAGE } = 1 "first" "other" } showing "first": the inner PAGE is instruction, not a page mark
    inner = (fld("begin") + instr(" IF ") + complex_field(" PAGE ", "1") + instr(' = 1 "first" "other" ')
             + fld("separate") + run("first") + fld("end"))
    assert rd(inner) == ("first", ["field"])


def test_read_field_nested_in_a_result():
    # a contents line: { HYPERLINK \l "_Toc1" } showing: Services, a tab, { PAGEREF _Toc1 \h } showing 3
    inner = (fld("begin") + instr(r' HYPERLINK \l "_Toc1" ') + fld("separate") + run("Services")
             + "<w:r><w:tab/></w:r>" + complex_field(r" PAGEREF _Toc1 \h ", "3") + fld("end"))
    assert rd(inner) == ("Services\t3", ["field"])
    with_page = (fld("begin") + instr(" QUOTE ") + fld("separate") + run("p ")
                 + complex_field(" PAGE ", "3") + fld("end"))
    assert rd(with_page) == ("p <page/>", ["field"])


def test_read_other_field_nested_in_a_page_field():
    inner = (run("a") + fld("begin") + instr(" PAGE ") + fld("separate") + run("1")
             + complex_field(" DATE ", "today") + fld("end") + run("b"))
    assert rd(inner) == ("a1todayb", ["field"])


def test_read_field_begun_and_never_ended():
    assert rd(run("a ") + fld("begin") + instr(" TOC \\o ") + fld("separate") + run("Contents")) == (
        "a Contents", ["field"])
    assert rd(fld("begin") + instr(" PAGE ") + fld("separate") + run("1")) == ("1", ["field"])
    assert rd(fld("begin") + instr(" PAGE ")) == ("", ["field"])


def test_read_field_ended_and_never_begun():
    assert rd(run("last line") + fld("end") + run(" after")) == ("last line after", ["field"])
    assert rd(fld("separate") + run("x")) == ("x", ["field"])


def test_read_field_inside_a_deletion_is_skipped_whole():
    inner = run("a") + '<w:del w:id="1" w:author="Clara">' + fld("begin") + (
        '<w:r><w:delInstrText> PAGE </w:delInstrText></w:r>') + fld("end") + "</w:del>" + run("b")
    assert rd(inner) == ("ab", ["change"])


@pytest.mark.parametrize("code, text", [
    (" PAGE ", "<page/>"), ("page", "<page/>"), (r"PAGE \* MERGEFORMAT", "<page/>"),
    (" NUMPAGES ", "<pages/>"), (r" numpages \* MergeFormat ", "<pages/>"),
])
def test_read_simple_page_field(code, text):
    assert rd(f'<w:fldSimple w:instr="{code}"><w:r><w:t>12</w:t></w:r></w:fldSimple>') == (text, [])
    assert rd(f'<w:fldSimple w:instr="{code}"/>') == (text, [])


def test_read_simple_page_field_has_the_marks_of_its_first_inner_run():
    inner = run("Page ") + '<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:b/></w:rPr><w:t>2</w:t></w:r></w:fldSimple>'
    assert rd(inner) == ("Page <b><page/></b>", [])
    fonts = (run("Page ", ARIAL)
             + f'<w:fldSimple w:instr=" PAGE "><w:r><w:rPr>{TIMES}</w:rPr><w:t>2</w:t></w:r></w:fldSimple>')
    assert rd(fonts) == ("Page <page/>", ["formatting"])


def test_read_other_simple_field_gives_its_runs_as_text():
    inner = (run("Dated ") + '<w:fldSimple w:instr=" DATE "><w:fldData>AAAA</w:fldData>'
             '<w:r><w:rPr><w:i/></w:rPr><w:t>25 December</w:t></w:r></w:fldSimple>')
    assert rd(inner) == ("Dated <i>25 December</i>", ["field"])
    assert rd('<w:fldSimple w:instr=" PAGEREF _Toc1 "><w:r><w:t>3</w:t></w:r></w:fldSimple>') == ("3", ["field"])


def test_read_has_is_in_its_fixed_order_and_names_each_thing_once():
    inner = ('<w:commentRangeStart w:id="1"/>' + run("a", ARIAL) + run("b", TIMES)
             + '<w:hyperlink r:id="rId1">' + run("c", ARIAL) + "</w:hyperlink>"
             + '<w:hyperlink r:id="rId2">' + run("d", ARIAL) + "</w:hyperlink>"
             + complex_field(" DATE ", "e", ARIAL)
             + '<w:ins w:id="4" w:author="Clara">' + run("f", ARIAL) + "</w:ins>"
             + '<w:r><w:drawing/><w:footnoteReference w:id="2"/><w:br w:type="page"/><w:softHyphen/></w:r>')
    assert read(para(inner)) == ([T("abcdef")], [
        "link", "field", "image", "comment", "change", "footnote", "page_break", "formatting", "other"])


# ---------------------------------------------------------------- the footer of a real file

def add_field(paragraph, code):
    """As Word writes a field itself: five runs, begin to end."""
    for kind in ("begin", None, "separate", "text", "end"):
        r = paragraph.add_run()
        if kind is None:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = f" {code} "
            r._r.append(it)
        elif kind == "text":
            r.text = "1"
        else:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._r.append(fc)


def test_read_the_footer_of_a_real_file():
    footer = Document().sections[0].footer
    paragraph = footer.paragraphs[0]
    paragraph.add_run("Page ")
    add_field(paragraph, "PAGE")
    paragraph.add_run(" of ")
    add_field(paragraph, "NUMPAGES")
    pieces, has = read(paragraph._p)
    assert pieces == [T("Page "), PAGE, T(" of "), PAGES]
    assert to_text(pieces) == "Page <page/> of <pages/>"
    assert plain(pieces) == "Page  of "
    assert has == []


def test_written_footer_reads_back():
    p = para()
    for r in new_runs(parse("Page <page/> of <b><pages/></b>"), None):
        p.append(r)
    pieces, has = read(parse_xml(p.xml))
    assert (to_text(pieces), has) == ("Page <page/> of <b><pages/></b>", [])


# ---------------------------------------------------------------- base_properties and the guarantee

LOOK = ('<w:rStyle w:val="Emphasis"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>{b}{i}'
        '<w:color w:val="1F3864"/><w:sz w:val="28"/>{mark}{u}')


def look(b=False, i=False, u=False, mark=False):
    return LOOK.format(b="<w:b/><w:bCs/>" if b else "", i="<w:i/><w:iCs/>" if i else "",
                       u='<w:u w:val="single"/>' if u else "", mark='<w:highlight w:val="yellow"/>' if mark else "")


def test_base_properties_is_the_first_run_without_its_marks():
    change = ('<w:rPrChange w:id="3" w:author="Clara" w:date="2026-12-25T10:00:00Z"><w:rPr><w:b/></w:rPr>'
              '</w:rPrChange>')
    p = para(run("a", look(b=True, i=True, u=True, mark=True) + change) + run("b", TIMES))
    before = p.xml
    base = base_properties(p)
    assert children(base) == [qn("w:rStyle"), qn("w:rFonts"), qn("w:color"), qn("w:sz")]
    assert base.find(qn("w:rFonts")).get(qn("w:ascii")) == "Arial"
    assert base.getparent() is None
    assert p.xml == before


def test_base_properties_is_none_without_a_run_or_without_properties():
    assert base_properties(para()) is None
    assert base_properties(para("<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>")) is None
    assert base_properties(para("<w:r><w:t>a</w:t></w:r>" + run("b", ARIAL))) is None
    assert base_properties(para("<w:r><w:rPr/><w:t>a</w:t></w:r>")) is None
    assert base_properties(para(run("a", '<w:b/><w:bCs/><w:i/><w:iCs/><w:u w:val="double"/>'
                                         '<w:highlight w:val="green"/>'))) is None


def test_base_properties_skips_deleted_runs_and_counts_inserted_and_linked_ones():
    deleted = f'<w:del w:id="1" w:author="Clara"><w:r><w:rPr>{TIMES}</w:rPr><w:delText>x</w:delText></w:r></w:del>'
    moved_away = f'<w:moveFrom w:id="5" w:author="Clara"><w:r><w:rPr>{TIMES}</w:rPr><w:t>x</w:t></w:r></w:moveFrom>'
    inserted = f'<w:ins w:id="2" w:author="Clara">{run("a", ARIAL)}</w:ins>'
    linked = f'<w:hyperlink r:id="rId1">{run("a", ARIAL)}</w:hyperlink>'
    for first in (inserted, linked):
        base = base_properties(para(deleted + moved_away + first + run("b", TIMES)))
        assert base.find(qn("w:rFonts")).get(qn("w:ascii")) == "Arial"
    assert base_properties(para(deleted)) is None


def test_base_properties_does_not_take_a_run_from_inside_a_picture():
    p = para(f"<w:r>{TEXT_BOX.replace('<w:r>', '<w:r><w:rPr>' + TIMES + '</w:rPr>', 1)}</w:r>" + run("a", ARIAL))
    assert base_properties(p) is None


def rewritten(p):
    """The paragraph as a `replace` with the text just read leaves it."""
    pieces, _ = read(p)
    again = para()
    for r in new_runs(pieces, base_properties(p)):
        again.append(r)
    return again


def test_a_text_read_and_written_back_keeps_its_marks_and_its_look():
    inner = (run("Fennick ", look(b=True)) + run("shall ", look()) + run("pay", look(i=True, u=True))
             + f"<w:r><w:rPr>{look(mark=True)}</w:rPr><w:tab/></w:r>"
             + run(" within ", look(b=True, i=True, u=True, mark=True))
             + complex_field(" PAGE ", "2", look(b=True)) + f"<w:r><w:rPr>{look()}</w:rPr><w:br/></w:r>"
             + run("days.", look()))
    p = para(inner)
    pieces, has = read(p)
    assert to_text(pieces) == ("<b>Fennick </b>shall <i><u>pay</u></i><mark>\t</mark>"
                               "<b><i><u><mark> within </mark></u></i><page/></b><br/>days.")
    assert "formatting" not in has
    again = rewritten(p)
    assert read(again) == (pieces, [])
    expected = children(parse_xml(f"<w:rPr {nsdecls('w')}>{look()}</w:rPr>"))
    for r in again.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        kept = [c.tag for c in rpr if c.tag not in (qn("w:b"), qn("w:i"), qn("w:u"), qn("w:highlight"))]
        assert kept == expected
        assert rpr.find(qn("w:bCs")) is None and rpr.find(qn("w:iCs")) is None


def test_the_guarantee_on_generated_paragraphs():
    rng = random.Random(1909)
    base = parse_xml(BASE.format(ns=nsdecls("w")))
    for _ in range(1500):
        pieces = random_pieces(rng)
        p = para()
        for r in new_runs(pieces, base if rng.random() < 0.7 else None):
            p.append(r)
        read_pieces, has = read(p)
        assert has == []
        again = rewritten(p)
        assert read(again) == (read_pieces, [])
        assert to_text(read(again)[0]) == to_text(pieces)


# ---------------------------------------------------------------- the rule: empty `has` means the same runs again
#
# Paragraphs are assembled at random from run-level XML a real file can hold. Whenever `read` announces
# nothing, writing the text read back must give the same runs. "The same" is decided here, apart from the
# module: the sequence of (run properties, content) after joining adjacent text of equal properties and
# dropping what carries no look (revision ids, proofing marks, bookmarks, xml:space, the cached result of a
# page field), and what the brief lets runs differ in (w:noProof, w:lang, w:rtl, and w:bCs / w:iCs that
# follow an on w:b / w:i).

GEN_ORDER = ("rStyle", "rFonts", "b", "bCs", "i", "iCs", "noProof", "color", "sz", "highlight", "u", "lang",
             "rPrChange")
GEN_LOOKS = [
    {},
    {"rFonts": '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'},
    {"rFonts": '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>', "color": '<w:color w:val="1F3864"/>',
     "sz": '<w:sz w:val="28"/>'},
    {"rStyle": '<w:rStyle w:val="Emphasis"/>', "sz": '<w:sz w:val="20"/>'},
    {"color": '<w:color xmlns:z="relative" w:val="ABCDEF"/>'},      # no canonical XML exists for this one
    {"color": '<w:color w:val="C00000"/>'},                         # the same properties, other values
    {"rFonts": '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'},
]
SAYS_NOTHING = ["<!--note-->", "<?pi note?>"]
ODD_MARKS = [
    {"b": '<w:b w:val="0"/>'}, {"i": '<w:i w:val="false"/>'}, {"u": '<w:u w:val="double"/>'},
    {"u": '<w:u w:val="none"/>'}, {"u": '<w:u w:val="single" w:color="FF0000"/>'},
    {"highlight": '<w:highlight w:val="green"/>'}, {"highlight": '<w:highlight w:val="none"/>'},
    {"bCs": "<w:bCs/>"}, {"b": "<w:b/>", "bCs": '<w:bCs w:val="0"/>'}, {"iCs": "<w:iCs/>"},
]
GEN_WORDS = ["Fennick", "Quarrow", "shall", "pay", " ", "  ", "<b>", "&lt;", "a < b", "&", "</i>", "<br/>", "é",
             "12.5"]
PAGE_CODES = [" PAGE ", "PAGE", " NUMPAGES ", " page ", r" PAGE \* MERGEFORMAT ", r" NUMPAGES  \* MergeFormat ",
              r" PAGE \* Arabic ", r" NUMPAGES \* roman ", r" PAGE \* roman \* MERGEFORMAT "]
RPR_CHANGE = ('<w:rPrChange w:id="9" w:author="Clara" w:date="2026-12-25T10:00:00Z"><w:rPr><w:b/></w:rPr>'
              '</w:rPrChange>')


def gen_rpr(rng, look):
    parts = dict(look if rng.random() < 0.95 else rng.choice(GEN_LOOKS))
    if rng.random() < 0.25:
        parts["b"] = rng.choice(["<w:b/>", '<w:b w:val="1"/>', '<w:b w:val="true"/>'])
        if rng.random() < 0.3:
            parts["bCs"] = "<w:bCs/>"
    if rng.random() < 0.25:
        parts["i"] = rng.choice(["<w:i/>", '<w:i w:val="on"/>'])
        if rng.random() < 0.3:
            parts["iCs"] = '<w:iCs w:val="1"/>'
    if rng.random() < 0.2:
        parts["u"] = '<w:u w:val="single"/>'
    if rng.random() < 0.2:
        parts["highlight"] = '<w:highlight w:val="yellow"/>'
    if rng.random() < 0.05:
        parts.update(rng.choice(ODD_MARKS))
    if rng.random() < 0.1:
        parts["noProof"] = "<w:noProof/>"
    if rng.random() < 0.1:
        parts["lang"] = '<w:lang w:val="nl-NL"/>'
    if rng.random() < 0.02:
        parts["rPrChange"] = RPR_CHANGE
    inner = "".join(parts[name] for name in GEN_ORDER if name in parts)
    if rng.random() < 0.05:
        inner = rng.choice(SAYS_NOTHING) + inner + rng.choice(SAYS_NOTHING)
    return f"<w:rPr>{inner}</w:rPr>" if inner or rng.random() < 0.3 else ""


def gen_rsid(rng):
    return rng.choice(["", "", ' w:rsidR="00A1B2C3"', ' w:rsidR="00A1B2C3" w:rsidRPr="00D4E5F6"'])


def gen_t(rng):
    words = [escape(rng.choice(GEN_WORDS) + rng.choice(["", " "])) for _ in range(rng.randint(1, 3))]
    between = rng.choice(SAYS_NOTHING) if rng.random() < 0.05 else ""
    return f'<w:t xml:space="preserve">{between.join(words)}</w:t>'


def g_text(rng, look):
    return f"<w:r{gen_rsid(rng)}>{gen_rpr(rng, look)}{gen_t(rng)}</w:r>"


def g_mixed(rng, look):
    content = "".join(rng.choice([gen_t(rng), "<w:tab/>", "<w:br/>", "<w:lastRenderedPageBreak/>", "<w:t/>"])
                      for _ in range(rng.randint(2, 4)))
    return f"<w:r{gen_rsid(rng)}>{gen_rpr(rng, look)}{content}</w:r>"


def g_tab(rng, look):
    return f"<w:r>{gen_rpr(rng, look)}<w:tab/></w:r>"


def g_br(rng, look):
    return f"<w:r>{gen_rpr(rng, look)}{rng.choice(['<w:br/>', '<w:br w:type=_textWrapping_/>'])}</w:r>".replace(
        "_", '"')


def g_page_break(rng, look):
    return f'<w:r>{gen_rpr(rng, look)}<w:br w:type="{rng.choice(["page", "column"])}"/></w:r>'


def g_complex(rng, look):
    rpr = gen_rpr(rng, look)
    shown = rpr if rng.random() < 0.85 else gen_rpr(rng, look)
    code = rng.choice(PAGE_CODES + [" PA<!--x-->GE ", r"PAGE<!--x--> \* roman"])
    locked = ' w:fldLock="true"' if rng.random() < 0.06 else ""
    data = "<w:fldData>AAAA</w:fldData>" if rng.random() < 0.04 else ""
    held = rng.choice([g_complex, g_simple, g_date])(rng, look) if rng.random() < 0.15 else ""
    return (f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"{locked}>{data}</w:fldChar></w:r>'
            f'<w:r>{rpr}<w:instrText xml:space="preserve">{code}</w:instrText></w:r>'
            f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
            f"<w:r{gen_rsid(rng)}>{shown}<w:t>{rng.randint(1, 40)}</w:t></w:r>{held}"
            f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>')


def g_simple(rng, look):
    inner = f"<w:r>{gen_rpr(rng, look)}<w:t>{rng.randint(1, 40)}</w:t></w:r>" if rng.random() < 0.8 else ""
    more = rng.choice([' w:fldLock="true"', ' w:dirty="true"']) if rng.random() < 0.08 else ""
    data = "<w:fldData>AAAA</w:fldData>" if rng.random() < 0.05 else ""
    held = rng.choice([g_complex, g_simple, g_date])(rng, look) if rng.random() < 0.15 else ""
    return f'<w:fldSimple w:instr="{rng.choice(PAGE_CODES)}"{more}>{data}{inner}{held}</w:fldSimple>'


def g_date(rng, look):
    rpr = gen_rpr(rng, look)
    return (f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>{rpr}<w:instrText> DATE </w:instrText></w:r>'
            f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>{rpr}<w:t>25 December 2026</w:t></w:r>'
            f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>')


def g_hyperlink(rng, look):
    return f'<w:hyperlink r:id="rId9">{g_text(rng, look)}</w:hyperlink>'


def g_symbol(rng, look):
    return f'<w:r>{gen_rpr(rng, look)}<w:sym w:font="Wingdings" w:char="F0FC"/></w:r>'


def g_hyphen(rng, look):
    return f"<w:r>{gen_rpr(rng, look)}<w:t>non</w:t><w:noBreakHyphen/><w:t>stop</w:t></w:r>"


def g_inserted(rng, look):
    return f'<w:ins w:id="5" w:author="Clara" w:date="2026-12-25T10:00:00Z">{g_text(rng, look)}</w:ins>'


def g_deleted(rng, look):
    return (f'<w:del w:id="6" w:author="Clara" w:date="2026-12-25T10:00:00Z"><w:r>{gen_rpr(rng, look)}'
            f"<w:delText>gone</w:delText></w:r></w:del>")


def g_conflict(rng, look):
    theirs = f'<w14:conflictIns w:id="11" w:author="Clara">{g_text(rng, look)}</w14:conflictIns>'
    mine = f'<w14:conflictDel w:id="12" w:author="Clara">{g_text(rng, look)}</w14:conflictDel>'
    return rng.choice([theirs, mine, mine + theirs])


def g_says_nothing(rng, look):
    return rng.choice(SAYS_NOTHING)


def g_comment(rng, look):
    return (f'<w:commentRangeStart w:id="3"/>{g_text(rng, look)}<w:commentRangeEnd w:id="3"/>'
            f'<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="3"/></w:r>')


def g_bookmark(rng, look):
    return f'<w:bookmarkStart w:id="7" w:name="_Ref7"/>{g_text(rng, look)}<w:bookmarkEnd w:id="7"/>'


def g_proofing(rng, look):
    return f'<w:proofErr w:type="spellStart"/>{g_text(rng, look)}<w:proofErr w:type="spellEnd"/>'


def g_empty_run(rng, look):
    return f"<w:r{gen_rsid(rng)}>{gen_rpr(rng, look)}</w:r>"


FEATURES = [(g_text, 30), (g_mixed, 8), (g_tab, 5), (g_br, 5), (g_page_break, 1.5), (g_complex, 8), (g_simple, 4),
            (g_date, 1.5), (g_hyperlink, 1.5), (g_symbol, 1), (g_hyphen, 1), (g_inserted, 1.5), (g_deleted, 1.5),
            (g_comment, 1.5), (g_bookmark, 4), (g_proofing, 4), (g_empty_run, 3), (g_conflict, 1),
            (g_says_nothing, 2)]


def random_paragraph(rng):
    look = rng.choice(GEN_LOOKS)
    makers = rng.choices([f for f, _ in FEATURES], weights=[w for _, w in FEATURES], k=rng.randint(1, 6))
    properties = '<w:pPr><w:jc w:val="center"/></w:pPr>' if rng.random() < 0.3 else ""
    return properties + "".join(make(rng, look) for make in makers)


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CARRIES_NO_LOOK = {qn("w:pPr"), qn("w:proofErr"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")}
MAY_DIFFER = {qn("w:noProof"), qn("w:lang"), qn("w:rtl")}
PAGE_CODE = re.compile(r"\s*(PAGE|NUMPAGES)(\s+\\\*\s*MERGEFORMAT)?\s*", re.IGNORECASE)


def elements(parent):
    return [child for child in parent if isinstance(child.tag, str)]


def canonical(el):
    attributes = sorted((name, value) for name, value in el.attrib.items()
                        if not name.startswith(W + "rsid") and name != qn("xml:space"))
    return (el.tag, tuple(attributes), "".join(el.itertext()), tuple(canonical(child) for child in elements(el)))


def plainly_on(el):
    return el is not None and dict(el.attrib) in ({}, {qn("w:val"): "1"}, {qn("w:val"): "true"}, {qn("w:val"): "on"})


def canonical_properties(r):
    rpr = r.find(qn("w:rPr"))
    out = []
    for child in elements(rpr) if rpr is not None else ():
        if child.tag in MAY_DIFFER:
            continue
        if child.tag in (qn("w:b"), qn("w:i")) and plainly_on(child):
            out.append(child.tag)
        elif (child.tag in (qn("w:bCs"), qn("w:iCs")) and plainly_on(child)
              and plainly_on(rpr.find(child.tag[:-2]))):
            continue
        else:
            out.append(canonical(child))
    return tuple(out)


def page_field(code):
    found = PAGE_CODE.fullmatch(code or "")
    return found and found.group(1).upper()


def simple_page_field(fld):
    """The kind of a `w:fldSimple` that is a page field and nothing more: no attribute but its
    instruction, and inside it only runs that hold text."""
    only_text = all(r.tag == qn("w:r") and all(held.tag in (qn("w:rPr"), qn("w:t")) for held in elements(r))
                    for r in elements(fld))
    return list(fld.attrib) == [qn("w:instr")] and only_text and page_field(fld.get(qn("w:instr")))


def run_level(p):
    """The paragraph as a flat list of (run properties, content), one entry per thing a run holds."""
    out = []
    for child in elements(p):
        if child.tag in CARRIES_NO_LOOK:
            continue
        if child.tag == qn("w:r"):
            properties = canonical_properties(child)
            for held in elements(child):
                said = "".join(held.itertext())
                if held.tag == qn("w:t"):
                    out.extend([(properties, ("text", said))] if said else [])
                elif held.tag == qn("w:tab"):
                    out.append((properties, ("tab",)))
                elif held.tag == qn("w:br") and dict(held.attrib) in ({}, {qn("w:type"): "textWrapping"}):
                    out.append((properties, ("br",)))
                elif (held.tag == qn("w:fldChar") and list(held.attrib) == [qn("w:fldCharType")]
                      and not elements(held)):
                    out.append((properties, ("fldChar", held.get(qn("w:fldCharType")))))
                elif held.tag == qn("w:instrText"):
                    out.append((properties, ("instruction", said)))
                elif held.tag not in (qn("w:rPr"), qn("w:lastRenderedPageBreak")):
                    out.append((properties, ("as it is", canonical(held))))
        elif child.tag == qn("w:fldSimple") and simple_page_field(child):
            inside = frozenset(canonical_properties(r) for r in elements(child)) or frozenset([()])
            out.append((inside, ("field", simple_page_field(child))))
        else:
            out.append(((), ("as it is", canonical(child))))
    return out


def same_runs(p):
    """What must not change: `run_level` with each page field that is complete and holds nothing but its
    own runs as one entry (the properties of all its runs, its kind), and adjacent text of equal
    properties joined."""
    flat, out, at = run_level(p), [], 0
    while at < len(flat):
        properties, content = flat[at]
        ends = [k for k in range(at + 1, len(flat)) if flat[k][1] == ("fldChar", "end")]
        if content == ("fldChar", "begin") and ends:
            whole = flat[at:ends[0] + 1]
            shown = next((k for k, (_, c) in enumerate(whole) if c == ("fldChar", "separate")), len(whole))
            kind = page_field("".join(c[1] for _, c in whole[:shown] if c[0] == "instruction"))
            its_own = all(c[0] in ("fldChar", "instruction", "text", "tab", "br") for _, c in whole)
            if kind and its_own and ("fldChar", "begin") not in [c for _, c in whole[1:]]:
                out.append((frozenset(properties for properties, _ in whole), ("field", kind)))
                at = ends[0] + 1
                continue
        if content[0] == "text" and out and out[-1][0] == properties and out[-1][1][0] == "text":
            out[-1] = (properties, ("text", out[-1][1][1] + content[1]))
        else:
            out.append((properties, content))
        at += 1
    return out


def written_back(p):
    """A copy of the paragraph whose content is the text just read, written as a `replace` writes it."""
    again = copy.deepcopy(p)
    for child in list(again):
        if child.tag != qn("w:pPr"):
            again.remove(child)
    for r in new_runs(read(p)[0], base_properties(p)):
        again.append(r)
    return again


def check_generated_paragraphs(seed, count=500):
    rng = random.Random(seed)
    silent = announced = 0
    for _ in range(count):
        xml = random_paragraph(rng)
        p = para(xml)
        before = p.xml
        pieces, has = read(p)
        if has:
            announced += 1
            continue
        silent += 1
        again = written_back(p)
        assert same_runs(again) == same_runs(p), xml
        assert read(again) == (pieces, []), xml
        assert p.xml == before
    return silent, announced


@pytest.mark.parametrize("seed", [11, 2026, 4711, 90210])
def test_when_has_is_empty_writing_the_text_back_gives_the_same_runs(seed):
    silent, announced = check_generated_paragraphs(seed)
    assert silent >= 50 and announced >= 50, (silent, announced)


def test_same_runs_tells_paragraphs_apart():
    # the judge itself: it must see each kind of loss, or the test above proves nothing
    plain_text = '<w:r><w:t xml:space="preserve">a b</w:t></w:r>'
    for other in ('<w:r><w:t>a</w:t></w:r><w:r><w:t>b</w:t></w:r>',
                  '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">a b</w:t></w:r>',
                  '<w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t xml:space="preserve">a b</w:t></w:r>',
                  '<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">a b</w:t></w:r>',
                  '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>',
                  plain_text + '<w:r><w:softHyphen/></w:r>',
                  plain_text + '<w:commentRangeStart w:id="1"/>',
                  f'<w:hyperlink r:id="rId1">{plain_text}</w:hyperlink>'):
        assert same_runs(para(other)) != same_runs(para(plain_text)), other
    for same in ('<w:r w:rsidR="00A1B2C3"><w:t xml:space="preserve">a </w:t></w:r><w:proofErr w:type="spellStart"/>'
                 '<w:r><w:rPr/><w:lastRenderedPageBreak/><w:t>b</w:t></w:r>',
                 '<w:bookmarkStart w:id="1" w:name="x"/><w:r><w:rPr><w:noProof/></w:rPr><w:t>a b</w:t></w:r>'):
        assert same_runs(para(same)) == same_runs(para(plain_text)), same
    bold_field = complex_field(" PAGE ", "7", "<w:b/>")
    assert same_runs(para(bold_field)) == same_runs(para(
        '<w:fldSimple w:instr="page \\* MERGEFORMAT"><w:r><w:rPr><w:b w:val="1"/><w:bCs/></w:rPr><w:t>1</w:t></w:r>'
        '</w:fldSimple>'))
    assert same_runs(para(bold_field)) != same_runs(para(complex_field(" PAGE ", "7")))
    assert same_runs(para(bold_field)) != same_runs(para(complex_field(" NUMPAGES ", "7", "<w:b/>")))
    assert same_runs(para(bold_field)) != same_runs(para(complex_field(r" PAGE \* roman ", "7", "<w:b/>")))
    assert same_runs(para(bold_field)) != same_runs(para(
        fld("begin", "<w:b/>") + instr(" PAGE ", "<w:b/>") + fld("separate") + run("7") + fld("end", "<w:b/>")))
    locked = bold_field.replace('w:fldCharType="begin"', 'w:fldCharType="begin" w:fldLock="true"')
    assert same_runs(para(bold_field)) != same_runs(para(locked))
    holding = bold_field.replace("7</w:t></w:r>", "7</w:t></w:r>" + NUMPAGES_SIMPLE)
    assert same_runs(para(bold_field)) != same_runs(para(holding))
    simple = '<w:fldSimple w:instr=" PAGE "{}><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r>{}</w:fldSimple>'
    assert same_runs(para(bold_field)) == same_runs(para(simple.format("", "")))
    assert same_runs(para(bold_field)) != same_runs(para(simple.format(' w:fldLock="true"', "")))
    assert same_runs(para(bold_field)) != same_runs(para(simple.format("", NUMPAGES_SIMPLE)))
    assert same_runs(para(bold_field)) != same_runs(para(simple.format("", "<w:fldData>AAAA</w:fldData>")))
    assert same_runs(para("<w:r><w:rPr><!--n--></w:rPr><w:t>a<!--n--> b</w:t></w:r><?pi n?>")) == same_runs(
        para(plain_text))


def test_module_exposes_the_contract():
    for name in ("Piece", "parse", "to_text", "plain", "read", "new_runs", "base_properties"):
        assert hasattr(inline, name)
