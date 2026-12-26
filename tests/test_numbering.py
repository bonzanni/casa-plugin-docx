"""Check numbering against Word's answers and round-trip the list writers."""
from __future__ import annotations

import io
import json
from pathlib import Path

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from lxml import etree

import numbering_corpus as corpus
import wml
from numbering import PRESETS, Number, Numbering, add_definition, num_for, parse_patterns
from refusal import Refused

GOLDEN = json.loads(Path(__file__).with_name("golden").joinpath("numbers.json").read_text())
PLAIN = Number(False, None, None, "", False, False, None, None)

# Zero-based corpus positions. All other cases must be exact throughout.
APPROX = {
    "other_formats": set(range(10)),
    "placeholder_of_a_deeper_level": {0, 1, 2, 3, 4},
    "restart_after_a_named_level_and_out_of_range": {2, 3, 4, 5, 7, 8, 10, 11, 13},
    "overridden_parent_met_through_a_child": {0},
    "missing_format_text_and_zero_starts": {4, 6, 8, 10},
    "tracked_marks_in_a_row_and_last": {9},  # a deleted mark with nothing to join: kept, Word's own number
}


@pytest.mark.parametrize("name", corpus.CASES)
def test_word(name):
    case = corpus.CASES[name]
    doc = docx.Document(io.BytesIO(corpus.build(case)))
    parts = doc.part.numbering_part.element, doc.styles.element
    before = list(map(etree.tostring, parts))
    numbering = Numbering(*parts)
    paragraphs = list(wml.paragraphs(doc.element.body))
    results = numbering.compute(paragraphs)
    assert list(map(etree.tostring, parts)) == before
    assert len(results) == len(paragraphs)
    numbers = []
    for p, result in zip(paragraphs, results):
        text = "".join(t.text or "" for t in p.iter() if t.tag in (qn("w:t"), qn("w:delText")))
        if name == "merged_cells" and not text:  # surrounding table cells and nested table padding
            assert result == PLAIN
            continue
        i = len(numbers)
        spec = case["paras"][i]
        assert text == ("" if isinstance(spec, dict) and spec.get("empty") else f"p{i}")
        if isinstance(spec, dict) and spec.get("change", "").endswith("deleted"):
            assert (result == PLAIN) == wml.joins_next(p)
        numbers.append(result)

    golden = GOLDEN[name]
    assert isinstance(golden, list) and len(golden) == len(numbers) == len(case["paras"])
    assert all(isinstance(item, str) for item in golden)
    assert {i for i, n in enumerate(numbers) if n.approx} == APPROX.get(name, set())
    if name.startswith("tracked_"):
        accepted = GOLDEN[name + "/accepted"]
        assert isinstance(accepted, list)
        if name == "tracked_marks_in_a_row_and_last":
            accepted = accepted[:-1]
        assert [n.text for n in numbers if n.numbered and not n.approx] == [value for _, value in accepted]
        return

    for i, (n, expected) in enumerate(zip(numbers, golden)):
        if name == "num_id_zero_and_missing" and i == 3:
            assert n == PLAIN
        elif not n.approx or (name == "other_formats" and i < 4):
            assert n.text == expected.replace("\uf0b7", "•"), i
            if not expected and name != "missing_format_text_and_zero_starts":
                assert n == PLAIN
            else:
                assert n.numbered


def test_names_and_starts():
    root = parse_xml(f'<w:numbering {corpus.W}/>')
    for i, name in enumerate(["solo", None, "pair", "pair", "list-7"]):
        root.append(parse_xml(corpus.abstract(i, [corpus.lvl(0, start=7)], name)))
    reader = Numbering(root, None)
    names = ["solo", "list-1", "list-2", "list-3", "list-4"]
    assert list(reader.lists()) == names
    assert reader.lists() == {name: ["1."] for name in names}
    for i, name in enumerate(names):
        assert reader.name_of(i) == name
        assert reader.abstract_id(name) == i
    assert reader.abstract_id("pair") is None
    assert reader.abstract_id("list-7") is None
    assert num_for(root, 0, restart_level=0) != num_for(root, 0)
    assert root.find(".//" + qn("w:startOverride")).get(wml.W_VAL) == "7"


def test_patterns():
    assert PRESETS == {"bullets": ["•", "–", "•"], "numbers": ["1.", "a.", "i."]}
    for patterns, formats, texts in [
        (PRESETS["bullets"], ["bullet"] * 3, PRESETS["bullets"]),
        (PRESETS["numbers"], ["decimal", "lowerLetter", "lowerRoman"], ["%1.", "%2.", "%3."]),
        (["Article 1", "(A)", "(I)"], ["decimal", "upperLetter", "upperRoman"], ["Article %1", "(%2)", "(%3)"]),
        (["a", "a.i", "a.i.1"], ["lowerLetter", "lowerRoman", "decimal"], ["%1", "%1.%2", "%1.%2.%3"]),
        (["11", "a1", "Éi"], ["bullet"] * 3, ["11", "a1", "Éi"]),
    ]:
        parsed = parse_patterns(patterns)
        assert [p["fmt"] for p in parsed] == formats
        assert [p["text"] for p in parsed] == texts
    levels = parse_patterns(["1", "1.1", "1.1.1", "(a)", "(i)"])
    assert [p["left"] for p in levels] == [709, 709, 709, 1418, 2127]
    assert all(p["hanging"] == 709 for p in levels)


@pytest.mark.parametrize("patterns", [["1.1"], ["1", "1.1", "1.a"], ["A", "a.1"], ["•", "1.1"]])
def test_bad_pattern(patterns):
    with pytest.raises(Refused) as exc:
        parse_patterns(patterns)
    assert patterns[-1] in exc.value.reason


def test_round_trip():
    doc = docx.Document()
    root = doc.part.numbering_part.element
    clauses = ["1", "1.1", "(a)", "(i)"]
    aid = add_definition(root, "clauses", clauses)
    first = num_for(root, aid)
    second = num_for(root, add_definition(root, "annex", ["(A)"]))
    restart = num_for(root, aid, restart_level=0)
    assert first == num_for(root, aid)
    assert restart != num_for(root, aid, restart_level=0)
    owners = [(first, 0), (first, 1), (first, 2), (first, 3), (second, 0),
              (first, 0), (restart, 0), (restart, 0), (second, 0)]
    for nid, level in owners:
        p = doc.add_paragraph("line")._p
        p.append(parse_xml(f'<w:pPr {corpus.W}><w:numPr><w:ilvl w:val="{level}"/>'
                           f'<w:numId w:val="{nid}"/></w:numPr></w:pPr>'))
    data = io.BytesIO()
    doc.save(data)
    doc = docx.Document(io.BytesIO(data.getvalue()))
    root = doc.part.numbering_part.element
    assert root.index(root.findall(qn("w:abstractNum"))[-1]) < root.index(root.find(qn("w:num")))
    reader = Numbering(root, doc.styles.element)
    assert reader.lists()["clauses"] == clauses
    assert reader.lists()["annex"] == ["(A)"]
    paragraphs = list(wml.paragraphs(doc.element.body))
    assert [reader.owner(p) for p in paragraphs] == owners
    numbers = reader.compute(paragraphs)
    assert reader.compute(paragraphs) == numbers
    assert [n.text for n in numbers] == ["1", "1.1", "(a)", "(i)", "(A)", "2", "1", "2", "(B)"]
    assert [i for i, n in enumerate(numbers) if n.restart] == [6]
    assert numbers[6] == Number(True, "clauses", 1, "1", False, True, restart, aid)
    assert Numbering(None, None).compute(paragraphs) == [PLAIN] * len(owners)


def test_definition_name_reuse():
    root = parse_xml(f'<w:numbering {corpus.W}/>')
    root.append(parse_xml(corpus.abstract(7, [corpus.lvl(0, start=7)], "outline")))
    before = etree.tostring(root)
    assert add_definition(root, "outline", ["1."]) == 7
    for name in ("outline", "list-8"):
        with pytest.raises(Refused):
            add_definition(root, name, ["a."])
    assert etree.tostring(root) == before
    with pytest.raises(Refused):
        parse_patterns(["1."] * 10)


def test_linked_restart_uses_backlink_and_keeps_own_counters():
    case = corpus.CASES["numbering_style_link"]
    doc = docx.Document(io.BytesIO(corpus.build(case)))
    root = doc.part.numbering_part.element
    nid = num_for(root, 91, restart_level=1)
    reader = Numbering(root, doc.styles.element)
    assert reader.lists()["list-91"] == ["1.", "a.", "i."]
    p = parse_xml(f'<w:p {corpus.W}><w:pPr><w:numPr><w:ilvl w:val="1"/>'
                  f'<w:numId w:val="{nid}"/></w:numPr></w:pPr></w:p>')
    assert reader.compute([p])[0] == Number(True, "list-91", 2, "a.", False, True, nid, 91)


@pytest.mark.parametrize("name,positions", [
    ("restart_override_value_and_sublevels", [3, 6, 9]),
    ("override_where_the_level_never_restarts", [2]),
    ("full_level_override", [5]),
    ("start_override_on_a_sublevel_again", [1]),
])
def test_applied_restarts(name, positions):
    doc = docx.Document(io.BytesIO(corpus.build(corpus.CASES[name])))
    reader = Numbering(doc.part.numbering_part.element, doc.styles.element)
    numbers = reader.compute(wml.paragraphs(doc.element.body))
    assert [i for i, n in enumerate(numbers) if n.restart] == positions


def test_the_reading_gives_patterns_that_define_the_same_list():
    root = parse_xml(f'<w:numbering {corpus.W}/>')
    patterns = ["1", "1.1", "(a)", "(i)", "Schedule A"]
    aid = add_definition(root, "clauses", patterns)
    for level in root.iter(qn("w:start")):
        level.set(wml.W_VAL, "7")
    reader = Numbering(root, None)
    assert reader.lists() == {"clauses": patterns}
    assert add_definition(root, "clauses", reader.lists()["clauses"]) == aid


def test_bad_numbers_in_a_file_do_not_stop_the_reading():
    doc = docx.Document(io.BytesIO(corpus.build(corpus.CASES["legal_up_and_down"])))
    root = doc.part.numbering_part.element
    for tag in ("w:start", "w:lvlRestart"):
        for el in list(root.iter(qn(tag)))[:2]:
            el.set(wml.W_VAL, "bad")
    next(root.iter(qn("w:lvl"))).attrib.pop(qn("w:ilvl"))
    root.append(parse_xml(f'<w:num {corpus.W} w:numId="x"><w:abstractNumId w:val="y"/></w:num>'))
    paragraphs = list(wml.paragraphs(doc.element.body))
    paragraphs[0].pPr.numPr.numId.set(wml.W_VAL, "bad")
    paragraphs[1].pPr.numPr.ilvl.set(wml.W_VAL, "bad")
    results = Numbering(root, doc.styles.element).compute(paragraphs)
    assert len(results) == len(paragraphs) and not results[0].numbered


def test_a_name_two_lists_share_is_refused():
    root = parse_xml(f'<w:numbering {corpus.W}/>')
    for i in (90, 91):
        root.append(parse_xml(corpus.abstract(i, [corpus.lvl(0)], "same")))
    with pytest.raises(Refused) as exc:
        add_definition(root, "same", ["1."])
    assert "list-90" in exc.value.reason and "list-91" in exc.value.reason


def test_a_deleted_paragraph_before_a_table_goes_when_none_of_its_text_survives():
    """Word 16, asked: accepting removes a wholly deleted paragraph that stands before a table."""
    w = corpus.W
    mark = '<w:pPr><w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>'
    body = parse_xml(
        f'<w:body {w}>'
        f'<w:p>{mark}<w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'
        '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
        f'<w:p>{mark}<w:r><w:t>stays</w:t></w:r></w:p>'
        '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
        '</w:body>')
    gone, stays = body[0], body[2]
    assert wml.joins_next(gone) and not wml.joins_next(stays)


def test_a_mark_that_prints_counts_as_text_left_before_a_table():
    w = corpus.W
    mark = '<w:pPr><w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>'
    table = '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
    body = parse_xml(
        f'<w:body {w}>'
        f'<w:p>{mark}<w:r><w:noBreakHyphen/></w:r></w:p>{table}'
        f'<w:p>{mark}<w:r><w:rPr><w:b/></w:rPr><w:commentReference w:id="3"/></w:r></w:p>{table}'
        f'<w:p>{mark}<w:r><w:t></w:t></w:r></w:p>{table}'
        '</w:body>')
    assert [wml.joins_next(p) for p in body.findall(wml.W_P)] == [False, True, True]


def test_text_inside_a_compatibility_branch_counts_as_text_left_before_a_table():
    w = corpus.W
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    body = parse_xml(
        f'<w:body {w} {mc}>'
        '<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>'
        '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:t>kept</w:t></mc:Choice>'
        '<mc:Fallback><w:t>kept</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>'
        '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
        '</w:body>')
    assert not wml.joins_next(body[0])
