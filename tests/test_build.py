"""Blocks to XML, the lists of a call and the empty document they go into."""
from __future__ import annotations

import base64
import io
import zipfile
import os
import subprocess

import docx
import pytest
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Twips
from lxml import etree

import build
import inline
import package_check
import wml
from fixtures import parts_of, saved
from numbering import PRESETS, Numbering, add_definition
from refusal import Refused

CLAUSES = ["1.", "1.1", "(a)", "(i)"]


def reopened(document):
    return docx.Document(io.BytesIO(saved(document)))


def body_of(document):
    return list(wml.paragraphs(document.element.body))


def text_of(p) -> str:
    return inline.to_text(inline.read(p)[0])


def numbers(document, paragraphs=None):
    """The numbers of the document's paragraphs, "" for one that has none."""
    root = document.part.part_related_by(RT.NUMBERING).element
    found = Numbering(root, document.styles.element).compute(paragraphs or body_of(document))
    return [n.text for n in found]


def write(document, blocks, define=None, lists=None):
    lists = lists or build.Lists(document, define)
    elements = build.make(document, blocks, lists, body_of(document))
    build.append(document, elements)
    return elements


def num_ids(elements):
    return [int(e.pPr.numPr.numId.val) for e in elements]


def numbering_root(document):
    return document.part.part_related_by(RT.NUMBERING).element


def without_numbering():
    document = docx.Document()
    for rid, rel in list(document.part.rels.items()):
        if rel.reltype == RT.NUMBERING:
            del document.part.rels[rid]
    # the template's list styles name lists of the part that is gone
    for num_pr in list(document.styles.element.iter(qn("w:numPr"))):
        num_pr.getparent().remove(num_pr)
    document = reopened(document)
    with pytest.raises(KeyError):
        document.part.part_related_by(RT.NUMBERING)
    return document


BLOCKS = [
    {"text": "Service agreement", "style": "Title", "align": "center"},
    {"type": "paragraph", "text": "Services", "list": "clauses", "style": "Heading 1", "keep_with_next": True},
    {"text": "Fennick & Sons <b>shall</b> <i>act</i>", "list": "clauses", "level": 2, "align": "justify"},
    {"text": "first", "list": "clauses", "level": 3},
    {"text": "deep", "level": 4},
    {"text": "deeper", "level": 4},
    {"text": "second", "list": "clauses", "level": 3},
    {"text": "Fees", "list": "clauses", "level": 1},
    {"text": "Schedule", "list": "clauses", "restart": True, "page_break_before": True},
    {"text": "Scope", "list": "clauses", "level": 2},
    {"text": "point", "list": "bullets", "align": "left"},
    {"text": "sub-point", "list": "bullets", "level": 2},
    {"rows": [["Item", "Fee"], ["Advice", "a<br/>b\tc"]], "type": "table", "widths_mm": [100, 60.5],
     "style": "Table Grid"},
    {"type": "page_break"},
    {"type": "table", "borders": False, "keep_together": True, "rows": [
        [["For Fennick", {"text": "<u>Name</u>", "align": "right"}], "For Oakes"],
        [["Terms:", {"text": "in a cell", "list": "clauses", "level": 2}], []],
        ["Date", "Page <page/> of <pages/>"]]},
    {"text": "Last", "list": "clauses", "level": 1},
    {},
]
PRINTED = ["", "1.", "1.1", "(a)", "(i)", "(ii)", "(b)", "2.", "1.", "1.1", "•", "–",
           "", "", "", "", "",
           "", "", "", "", "1.2", "", "", "", "2.", ""]
TEXTS = ["Service agreement", "Services", "Fennick & Sons <b>shall</b> <i>act</i>", "first", "deep", "deeper",
         "second", "Fees", "Schedule", "Scope", "point", "sub-point", "Item", "Fee", "Advice", "a<br/>b\tc", "",
         "For Fennick", "<u>Name</u>", "For Oakes", "Terms:", "in a cell", "", "Date",
         "Page <page/> of <pages/>", "Last", ""]


@pytest.fixture(scope="module")
def full() -> bytes:
    document = build.new_document()
    write(document, BLOCKS, {"clauses": CLAUSES})
    return saved(document)


# ---------------------------------------------------------------- every block kind

def test_every_block_comes_back(full):
    document = docx.Document(io.BytesIO(full))
    paragraphs = body_of(document)
    assert [text_of(p) for p in paragraphs] == TEXTS
    assert numbers(document) == PRINTED
    tags = [etree.QName(e).localname for e in document.element.body]
    assert tags == ["p"] * 12 + ["tbl", "p", "tbl", "p", "p", "sectPr"]
    levels = [n.level for n in Numbering(numbering_root(document), document.styles.element).compute(paragraphs)]
    assert levels[:12] == [None, 1, 2, 3, 4, 4, 3, 1, 1, 2, 1, 2]


def test_the_paragraph_fields(full):
    ps = docx.Document(io.BytesIO(full)).paragraphs
    assert [p.style.name for p in ps[:3]] == ["Title", "Heading 1", "Normal"]
    assert [str(ps[i].alignment).split()[0] for i in (0, 2, 10)] == ["CENTER", "JUSTIFY", "LEFT"]
    assert [i for i, p in enumerate(ps) if p.paragraph_format.keep_with_next] == [1]
    assert [i for i, p in enumerate(ps) if p.paragraph_format.page_break_before] == [8]
    (br,) = ps[12]._p.iter(qn("w:br"))
    assert br.get(qn("w:type")) == "page" and len(ps[12].runs) == 1
    assert ps[-1]._p.pPr is None and len(ps[-1]._p) == 0       # an empty block: an empty paragraph


def test_the_bordered_table(full):
    table = docx.Document(io.BytesIO(full)).tables[0]
    tbl = table._tbl
    assert table.style.name == "Table Grid"
    borders = tbl.tblPr.find(qn("w:tblBorders"))
    assert [etree.QName(b).localname for b in borders] == ["top", "left", "bottom", "right", "insideH", "insideV"]
    assert {(b.get(qn("w:val")), b.get(qn("w:sz"))) for b in borders} == {("single", "4")}
    widths = [round(100 * 56.6929), round(60.5 * 56.6929)]
    assert [int(g.get(qn("w:w"))) for g in tbl.tblGrid] == widths
    assert [int(w.get(qn("w:w"))) for w in tbl.iter(qn("w:tcW"))] == widths * 2
    assert tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")) == str(sum(widths))
    assert not list(tbl.iter(qn("w:cantSplit"))) and not list(tbl.iter(qn("w:keepNext")))


def test_the_table_kept_together(full):
    document = docx.Document(io.BytesIO(full))
    table = document.tables[1]
    assert table._tbl.tblPr.find(qn("w:tblBorders")) is None and table._tbl.tblPr.find(qn("w:tblStyle")) is None
    assert len(list(table._tbl.iter(qn("w:cantSplit")))) == 3
    kept = [[all(p.paragraph_format.keep_with_next for p in cell.paragraphs) for cell in row.cells]
            for row in table.rows]
    assert kept == [[True, True], [True, True], [False, False]]
    section = document.sections[0]
    text_width = round((section.page_width - section.left_margin - section.right_margin) / Twips(1))
    grid = [int(g.get(qn("w:w"))) for g in table._tbl.tblGrid]
    assert sum(grid) == text_width and abs(grid[0] - grid[1]) <= 1


def table_width(document, before):
    (tbl,) = build.make(document, [{"type": "table", "rows": [["a", "b", "c"]]}], build.Lists(document), before)
    widths = [int(g.get(qn("w:w"))) for g in tbl.tblGrid]
    assert str(sum(widths)) == tbl.tblPr.find(qn("w:tblW")).get(qn("w:w"))
    return sum(widths)


def test_a_table_fills_the_text_width_of_the_section_it_lands_in():
    document = build.new_document(page={"size": "A4"})
    document.add_paragraph("In the first")
    second = document.add_section()
    second.left_margin = second.right_margin = Mm(45)
    document.add_paragraph("In the second")
    paragraphs = body_of(document)
    assert abs(table_width(document, []) - 160 * build.TWIPS_PER_MM) <= 2
    assert abs(table_width(document, paragraphs[:1]) - 160 * build.TWIPS_PER_MM) <= 2
    assert abs(table_width(document, paragraphs) - 120 * build.TWIPS_PER_MM) <= 2


def test_a_gutter_at_the_side_takes_from_the_text_width_and_one_at_the_top_does_not():
    base = build.new_document(page={"size": "A4"})
    base.sections[0].gutter = Mm(12)
    assert abs(table_width(build.new_document(saved(base)), []) - 148 * build.TWIPS_PER_MM) <= 2
    at_top = OxmlElement("w:gutterAtTop")
    base.settings.element.find(qn("w:zoom")).addnext(at_top)
    assert abs(table_width(build.new_document(saved(base)), []) - 160 * build.TWIPS_PER_MM) <= 2
    at_top.set(qn("w:val"), "0")
    assert abs(table_width(build.new_document(saved(base)), []) - 148 * build.TWIPS_PER_MM) <= 2


HUGE = [10**309, -10**309, 10**5000, 1e308, float("inf"), float("nan")]


@pytest.mark.parametrize("number", HUGE, ids=range(len(HUGE)))
def test_a_number_of_any_size_is_refused_and_never_raises(number):
    document = build.new_document()
    table = {"type": "table", "rows": [["a", "b"]]}
    for field, block in [
        ("widths_mm", {**table, "widths_mm": [number, 1.5]}), ("widths_mm", {**table, "widths_mm": [1.5, number]}),
        ("widths_mm", {**table, "widths_mm": number}), ("level", {"list": "bullets", "level": number}),
        ("text", {"text": number}), ("style", {"style": number}), ("list", {"list": [number]}),
        ("align", {"align": number}), ("type", {"type": number}), ("restart", {"restart": number}),
        ("rows", {"type": "table", "rows": [[number]]}), ("rows", {"type": "table", "rows": [[[number]]]}),
        ("rows", {"type": "table", "rows": [number]}),
        ("rows", {"type": "table", "rows": [[[{"type": number}]]]}), ("object", number)]:
        with pytest.raises(Refused, match=field) as exc:
            build.check_blocks(document, [block])
        assert len(exc.value.reason) < 1500
    for page in ({"margins_mm": {"left": number}}, {"margins_mm": number}, {"size": number}, number):
        with pytest.raises(Refused, match="page"):
            build.new_document(page=page)
    for define in ({"new": number}, {"new": [number]}):
        with pytest.raises(Refused, match="new"):
            build.Lists(document, define)
    if isinstance(number, int):
        with pytest.raises(Refused, match="level"):
            build.Lists(document).number(OxmlElement("w:p"), "bullets", number, False, [])


def test_a_style_is_found_whatever_its_case():
    document = build.new_document()
    document.styles.add_style("Notes", WD_STYLE_TYPE.PARAGRAPH)
    document.styles.add_style("notes", WD_STYLE_TYPE.PARAGRAPH)
    write(document, [{"style": "hEADING 2"}, {"style": "notes"}, {"style": "Notes"}])
    assert [p.style.name for p in document.paragraphs] == ["Heading 2", "notes", "Notes"]


def test_false_is_the_same_as_absent():
    document = build.new_document()
    (p,) = write(document, [{"keep_with_next": False, "page_break_before": False, "restart": False}])
    assert len(p) == 0


def test_make_leaves_the_body_and_the_callers_list_alone():
    document = build.new_document()
    before = []
    elements = build.make(document, BLOCKS, build.Lists(document, {"clauses": CLAUSES}), before)
    assert before == [] and body_of(document) == []
    assert len(elements) == len(BLOCKS) and all(e.getparent() is None for e in elements)


# ---------------------------------------------------------------- the file is well formed

ORDER = {
    "pPr": """pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd
        tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi
        adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection
        textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange""",
    "numPr": "ilvl numId numberingChange ins",
    "tbl": "tblPr tblGrid tr",
    "tblPr": """tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc
        tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange""",
    "trPr": """cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc
        hidden ins del trPrChange""",
    "tcPr": """cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign
        hideMark headers cellIns cellDel cellMerge tcPrChange""",
    "tr": "tblPrEx trPr tc",
    "tc": "tcPr p",
    "lvl": "start numFmt lvlRestart pStyle isLgl suff lvlText lvlPicBulletId legacy lvlJc pPr rPr",
    "abstractNum": "nsid multiLevelType tmpl name styleLink numStyleLink lvl",
    "num": "abstractNumId lvlOverride",
    "numbering": "numPicBullet abstractNum num numIdMacAtCleanup",
}


@pytest.mark.parametrize("name", ORDER)
def test_children_are_in_schema_order(full, name):
    document = docx.Document(io.BytesIO(full))
    order, seen = ORDER[name].split(), 0
    for root in (document.element, numbering_root(document)):
        for el in root.iter(qn(f"w:{name}")):
            places = [order.index(etree.QName(child).localname) for child in el]
            assert places == sorted(places)
            seen += 1
    assert seen


def test_the_file_passes_the_package_check(full):
    package_check.check(full)


@pytest.mark.skipif(not os.environ.get("DOCX_SKILL_DIR"), reason="DOCX_SKILL_DIR is not set")
def test_the_schema_validator_accepts_the_file(full, tmp_path):
    file = tmp_path / "full.docx"
    file.write_bytes(full)
    script = os.path.join(os.environ["DOCX_SKILL_DIR"], "scripts", "office", "validate.py")
    env = {k: v for k, v in os.environ.items() if k != "PYTHONPATH"}
    done = subprocess.run(["uv", "run", "-q", "--python", "3.11", "--no-project", "--with", "lxml", "--with",
                           "defusedxml", "python", script, str(file)],
                          capture_output=True, text=True, cwd=tmp_path, env=env)
    assert done.returncode == 0, done.stdout + done.stderr


# ---------------------------------------------------------------- lists

def test_a_named_list_of_the_file_and_an_unnamed_one():
    document = build.new_document()
    root = numbering_root(document)
    named = add_definition(root, "terms", ["1)", "a)"])
    unnamed = add_definition(root, "passing", ["A."])
    el = next(a for a in root.findall(qn("w:abstractNum")) if a.get(qn("w:abstractNumId")) == str(unnamed))
    el.remove(el.find(qn("w:name")))
    size = len(root.findall(qn("w:abstractNum")))
    made = write(document, [{"list": "terms"}, {"list": "terms", "level": 2}, {"list": f"list-{unnamed}"}])
    assert numbers(document) == ["1)", "a)", "A."]
    found = Numbering(root, document.styles.element).compute(made)
    assert [n.abstract_id for n in found] == [named, named, unnamed]
    assert len(root.findall(qn("w:abstractNum"))) == size


def test_define_adds_and_the_same_patterns_again_add_nothing():
    document = build.new_document()
    root = numbering_root(document)
    build.Lists(document, {"clauses": CLAUSES})
    once = etree.tostring(root)
    build.Lists(document, {"clauses": list(CLAUSES)})
    assert etree.tostring(root) == once
    assert Numbering(root, None).lists()["clauses"] == CLAUSES


@pytest.mark.parametrize("define, words", [
    ({"clauses": ["1)"]}, ["clauses"]),
    ({"list-7": ["1."]}, ["list-7"]),
    ({"new": ["1.", "1.1.1"]}, ["new", "1.1.1"]),
    ({"new": []}, ["new"]),
    ({"new": "1."}, ["new"]),
    ({"new": [1]}, ["new"]),
    ({"new": ["1.", ""]}, ["new", "level 2"]),
    ({"new": ["1.\n"]}, ["new", "level 1", "newline"]),
    ({"new": ["\x01"]}, ["new", "level 1"]),
    ({"new": ["1.", "%1"]}, ["new", "level 2", "%"]),
    ({"new": ["1."] * 10}, ["new", "nine"]),
    ({"": ["1."]}, ["name"]),
    ({"a\nb": ["1."]}, ["name"]),
    (["1."], ["lists"]),
])
def test_a_definition_refused(define, words):
    document = build.new_document()
    build.Lists(document, {"clauses": CLAUSES})
    root = numbering_root(document)
    before = etree.tostring(root)
    with pytest.raises(Refused) as exc:
        build.Lists(document, define)
    assert all(word in exc.value.reason for word in words), exc.value.reason
    assert etree.tostring(root) == before


def test_a_literal_percent_sign_and_marks_stay_literal():
    document = build.new_document()
    write(document, [{"list": "odd"}], {"odd": ["1 % <b>"]})
    assert numbers(document) == ["1 % <b>"]


def test_presets_are_created_once():
    document = build.new_document()
    root = numbering_root(document)
    size = len(root.findall(qn("w:abstractNum")))
    write(document, [{"list": "numbers"}, {"list": "bullets"}, {"list": "numbers", "level": 2}])
    write(document, [{"list": "numbers"}, {"list": "bullets", "level": 3}])
    assert numbers(document) == ["1.", "•", "a.", "2.", "•"]
    assert len(root.findall(qn("w:abstractNum"))) == size + 2
    assert Numbering(root, None).lists()["numbers"] == PRESETS["numbers"]


def test_a_preset_name_defined_in_the_call_is_that_list():
    document = build.new_document()
    write(document, [{"list": "bullets"}], {"bullets": ["*"]})
    assert numbers(document) == ["*"]


def test_restart_makes_a_new_instance_that_the_next_ones_follow():
    document = build.new_document()
    made = write(document, [
        {"list": "c"}, {"list": "c"}, {"list": "c", "level": 2}, {"list": "c", "level": 2, "restart": True},
        {"list": "c", "level": 2}, {"list": "c", "restart": True}, {"level": 1}, {"level": 1, "restart": True},
        {"list": "c"}], {"c": CLAUSES})
    assert numbers(document) == ["1.", "2.", "2.1", "2.1", "2.2", "1.", "2.", "1.", "2."]
    ids = num_ids(made)
    assert ids[0] == ids[1] == ids[2] and ids[3] == ids[4] and ids[5] == ids[6] and ids[7] == ids[8]
    assert len(set(ids)) == 4


def test_a_level_alone_joins_the_nearest_numbered_paragraph_before():
    document = build.new_document()
    lists = build.Lists(document, {"c": CLAUSES, "d": ["A."]})
    first = write(document, [{"list": "c"}, {"list": "c", "restart": True}, {"text": "plain"}], lists=lists)
    write(document, [{"list": "d"}], lists=lists)
    p = OxmlElement("w:p")
    lists.number(p, None, 2, False, first)      # placed before the paragraph of the other list
    assert (p.pPr.numPr.numId.val, p.pPr.numPr.ilvl.val) == (num_ids(first[:2])[1], 1)
    q = OxmlElement("w:p")
    lists.number(q, "c", None, False, body_of(document))    # past the paragraph of the other list
    assert (q.pPr.numPr.numId.val, q.pPr.numPr.ilvl.val) == (num_ids(first[:2])[1], 0)


def test_a_level_alone_joins_a_list_a_style_gives():
    document = build.new_document()
    build.append(document, build.make(document, [{"style": "List Number"}, {"level": 1}],
                                      build.Lists(document), []))
    assert numbers(document) == ["1.", "2."]


@pytest.mark.parametrize("name, level, words", [
    (None, 1, ["level", "before"]),
    ("clause", 1, ["clause", "clauses", "bullets", "numbers"]),
    ("clauses", 5, ["5", "clauses", "4"]),
    ("clauses", 0, ["0", "clauses"]),
    ("bullets", 4, ["4", "bullets", "3"]),
])
def test_a_paragraph_refused_by_its_list(name, level, words):
    document = build.new_document()
    lists = build.Lists(document, {"clauses": CLAUSES})
    p = OxmlElement("w:p")
    with pytest.raises(Refused) as exc:
        lists.number(p, name, level, False, [])
    assert all(word in exc.value.reason for word in words), exc.value.reason
    assert len(p) == 0


def test_make_names_the_block_its_list_refuses():
    document = build.new_document()
    with pytest.raises(Refused) as exc:
        write(document, [{"text": "a"}, {"list": "nowhere"}])
    assert exc.value.reason.startswith("block 2: ") and "nowhere" in exc.value.reason
    assert body_of(document) == []


def test_a_document_with_no_numbering_part_gets_one_when_needed():
    document = without_numbering()
    lists = build.Lists(document)
    build.make(document, [{"text": "plain"}], lists, [])
    with pytest.raises(Refused):
        build.make(document, [{"list": "nowhere"}], lists, [])
    assert "word/numbering.xml" not in parts_of(saved(document))
    write(document, [{"list": "numbers"}, {"list": "numbers"}], lists=lists)
    data = saved(document)
    package_check.check(data)
    assert numbers(docx.Document(io.BytesIO(data))) == ["1.", "2."]

    defined = without_numbering()
    write(defined, [{"list": "c", "level": 1}, {"list": "c", "level": 2}], {"c": CLAUSES})
    assert numbers(reopened(defined)) == ["1.", "1.1"]


# ---------------------------------------------------------------- refusals of check_blocks

@pytest.mark.parametrize("block, words", [
    ("text", ["object"]),
    ({"type": "heading"}, ["type", "heading", "page_break"]),
    ({"type": ["table"]}, ["type"]),
    ({"txt": "a"}, ["txt", "text"]),
    ({"type": "table", "rows": [["a"]], "text": "b"}, ["text", "rows"]),
    ({"type": "page_break", "text": "b"}, ["text"]),
    ({"text": 5}, ["text"]),
    ({"text": None}, ["text"]),
    ({"text": "a\nb"}, ["text", "newline"]),
    ({"text": "<b>a"}, ["text", "<b>"]),
    ({"style": "Headng 1"}, ["style", "Headng 1", "Heading 1", "Title"]),
    ({"style": "Table Grid"}, ["style", "Table Grid"]),
    ({"style": 1}, ["style"]),
    ({"list": 1}, ["list"]),
    ({"list": ""}, ["list"]),
    ({"level": "1"}, ["level"]),
    ({"level": True}, ["level"]),
    ({"level": 1.0}, ["level"]),
    ({"list": "c", "level": 0}, ["level", "1 to 9"]),
    ({"list": "c", "level": 10}, ["level", "1 to 9"]),
    ({"list": "c", "restart": "yes"}, ["restart"]),
    ({"restart": True}, ["restart", "list"]),
    ({"align": "centre"}, ["align", "center"]),
    ({"align": ["left"]}, ["align"]),
    ({"keep_with_next": "false"}, ["keep_with_next"]),
    ({"page_break_before": 1}, ["page_break_before"]),
    ({"type": "table"}, ["rows"]),
    ({"type": "table", "rows": []}, ["rows"]),
    ({"type": "table", "rows": [[]]}, ["rows"]),
    ({"type": "table", "rows": "a"}, ["rows"]),
    ({"type": "table", "rows": [["a"], "b"]}, ["rows", "row 2"]),
    ({"type": "table", "rows": [["a", "b"], ["c"]]}, ["rows", "row 2"]),
    ({"type": "table", "rows": [["a"] * 64]}, ["rows", "63"]),
    ({"type": "table", "rows": [["a", 1]]}, ["rows", "row 1, cell 2"]),
    ({"type": "table", "rows": [["a", "b\n"]]}, ["rows", "row 1, cell 2", "newline"]),
    ({"type": "table", "rows": [["a", ["b", 1]]]}, ["rows", "row 1, cell 2", "paragraph 2"]),
    ({"type": "table", "rows": [[[{"txt": "b"}]]]}, ["rows", "row 1, cell 1", "paragraph 1", "txt"]),
    ({"type": "table", "rows": [[[{"type": "page_break"}]]]}, ["rows", "row 1, cell 1", "page_break"]),
    ({"type": "table", "rows": [["a"]], "borders": "no"}, ["borders"]),
    ({"type": "table", "rows": [["a"]], "keep_together": 1}, ["keep_together"]),
    ({"type": "table", "rows": [["a"]], "style": "Title"}, ["style", "Title", "Table Grid"]),
    ({"type": "table", "rows": [["a"]], "widths_mm": [10, 20]}, ["widths_mm", "2", "1"]),
    ({"type": "table", "rows": [["a"]], "widths_mm": 10}, ["widths_mm"]),
    ({"type": "table", "rows": [["a"]], "widths_mm": ["10"]}, ["widths_mm"]),
    ({"type": "table", "rows": [["a"]], "widths_mm": [0]}, ["widths_mm"]),
    ({"type": "table", "rows": [["a"]], "widths_mm": [float("nan")]}, ["widths_mm"]),
])
def test_a_block_refused(block, words):
    document = build.new_document()
    lists = build.Lists(document)
    before = parts_of(saved(document))
    blocks = [{"text": "fine", "list": "bullets"}, {"type": "page_break"}, block]
    for refuse in (lambda: build.check_blocks(document, blocks), lambda: build.make(document, blocks, lists, [])):
        with pytest.raises(Refused) as exc:
            refuse()
        assert exc.value.reason.startswith("block 3: "), exc.value.reason
        assert all(word in exc.value.reason for word in words), exc.value.reason
    assert parts_of(saved(document)) == before


def test_a_table_directly_after_a_table_is_refused():
    document = build.new_document()
    table = {"type": "table", "rows": [["a"]]}
    with pytest.raises(Refused) as exc:
        build.make(document, [table, {}, table, table], build.Lists(document), [])
    assert exc.value.reason == ("block 4: a table directly after a table; Word would join them. Put a "
                                "paragraph between them, an empty one will do.")
    assert len(build.make(document, [table, {}, table], build.Lists(document), [])) == 3


@pytest.mark.parametrize("blocks", [None, {"text": "a"}, "a"])
def test_blocks_that_are_not_a_list_are_refused(blocks):
    with pytest.raises(Refused, match="blocks"):
        build.check_blocks(build.new_document(), blocks)


# ---------------------------------------------------------------- the empty document

def a_base() -> bytes:
    document = docx.Document()
    add_definition(numbering_root(document), "clauses", CLAUSES)
    document.styles.add_style("Recital", WD_STYLE_TYPE.PARAGRAPH)
    document.add_paragraph("Old text")
    document.add_section()
    document.add_table(1, 1)
    document.element.body.insert(0, parse_xml(
        f'<w:sdt {nsdecls("w")}><w:sdtContent><w:p/></w:sdtContent></w:sdt>'))
    section = document.sections[-1]
    section.header.is_linked_to_previous = section.footer.is_linked_to_previous = False
    section.header.paragraphs[0].text, section.footer.paragraphs[0].text = "Letterhead", "Foot"
    section.different_first_page_header_footer = True
    return saved(document)


def test_a_base_is_emptied_and_keeps_its_look():
    old = docx.Document(io.BytesIO(a_base()))
    document = build.new_document(a_base())
    (section,) = document.sections
    assert [etree.QName(e).localname for e in document.element.body] == ["sectPr"]
    assert etree.tostring(section._sectPr) == etree.tostring(old.sections[-1]._sectPr)
    write(document, [{"text": "New", "style": "Recital"}, {"list": "clauses"}])
    data = saved(document)
    package_check.check(data)
    document = docx.Document(io.BytesIO(data))
    assert [p.text for p in document.paragraphs] == ["New", ""] and numbers(document) == ["", "1."]
    section = document.sections[0]
    assert section.header.paragraphs[0].text == "Letterhead" and section.footer.paragraphs[0].text == "Foot"
    assert section.different_first_page_header_footer


def test_what_the_last_section_inherits_survives():
    base = docx.Document()
    first = base.sections[0]
    first.different_first_page_header_footer = True
    first.header.paragraphs[0].text, first.footer.paragraphs[0].text = "Old head", "Old foot"
    first.first_page_footer.paragraphs[0].text = "First foot"
    middle = base.add_section()
    middle.footer.is_linked_to_previous = False
    middle.footer.paragraphs[0].text = "Nearest foot"
    last = base.add_section()
    last.header.is_linked_to_previous = False
    last.header.paragraphs[0].text = "Own head"
    last.different_first_page_header_footer = True
    document = build.new_document(saved(base))
    write(document, [{"text": "New"}])
    data = saved(document)
    package_check.check(data)
    (section,) = docx.Document(io.BytesIO(data)).sections
    assert section.header.paragraphs[0].text == "Own head"
    assert section.footer.paragraphs[0].text == "Nearest foot"
    assert section.first_page_footer.paragraphs[0].text == "First foot"
    assert section.first_page_header.is_linked_to_previous and section.even_page_footer.is_linked_to_previous
    tags = [etree.QName(e).localname for e in section._sectPr]
    assert tags[:3] == ["headerReference", "footerReference", "footerReference"] and "pgSz" == tags[3]


W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
COMMENTS_EXTENDED = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"


def add_part(document, name: str, content_type: str, reltype: str, xml: str) -> Part:
    part = Part(PackURI(f"/word/{name}.xml"), content_type, xml.encode(), document.part.package)
    document.part.relate_to(part, reltype)
    return part


def an_annotated_base() -> bytes:
    """``a_base`` with two comments, a footnote, an endnote, a link in the body and one in the footnote."""
    document = docx.Document(io.BytesIO(a_base()))
    document.styles.add_style("Comment Reference", WD_STYLE_TYPE.CHARACTER)
    p = document.paragraphs[0]
    for words in ("Zanzibar is too far", "Quagmire ahead"):
        document.add_comment(runs=p.runs[0], text=words, author="Reviewer", initials="R")
    add_part(document, "commentsExtended",
             "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
             COMMENTS_EXTENDED, f'<w15:commentsEx xmlns:w15="{W15}"><w15:commentEx w15:paraId="1A2B3C4D" '
                                f'w15:done="0"/></w15:commentsEx>')
    for kind, content_type, reltype in (("footnote", CT.WML_FOOTNOTES, RT.FOOTNOTES),
                                        ("endnote", CT.WML_ENDNOTES, RT.ENDNOTES)):
        separators = "".join(
            f'<w:{kind} w:type="{t}" w:id="{i}"><w:p><w:r><w:{mark}/></w:r></w:p></w:{kind}>'
            for i, (t, mark) in enumerate((("separator", "separator"), ("continuationSeparator",
                                           "continuationSeparator"), ("continuationNotice", "t")), -1))
        note = (f'<w:{kind} w:id="2"><w:p><w:hyperlink r:id="rId1"><w:r><w:t>Xylophone {kind}</w:t></w:r>'
                f'</w:hyperlink></w:p></w:{kind}>')
        part = add_part(document, f"{kind}s", content_type, reltype,
                        f'<w:{kind}s {nsdecls("w", "r")}>{separators}{note}</w:{kind}s>')
        assert part.relate_to(f"https://xylophone.example/{kind}", RT.HYPERLINK, is_external=True) == "rId1"
        p.add_run()._r.append(parse_xml(f'<w:{kind}Reference {nsdecls("w")} w:id="2"/>'))
    link = document.part.relate_to("https://xylophone.example/body", RT.HYPERLINK, is_external=True)
    p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{link}"><w:r><w:t>x</w:t></w:r></w:hyperlink>'))
    return saved(document)


def test_nothing_said_about_the_old_text_comes_along():
    base = an_annotated_base()
    old = parts_of(base)
    words = (b"Zanzibar", b"Quagmire", b"ylophone", b"1A2B3C4D", b"Old text")
    assert all(any(word in part for part in old.values()) for word in words)
    document = build.new_document(base)
    write(document, [{"text": "New", "list": "clauses"}])
    data = saved(document)
    package_check.check(data, baseline=base)
    parts = parts_of(data)
    assert [(word, name) for word in words for name, part in parts.items() if word in part] == []
    assert len(etree.fromstring(parts["word/comments.xml"])) == 0
    assert len(etree.fromstring(parts["word/commentsExtended.xml"])) == 0
    for kind in ("footnote", "endnote"):
        notes = etree.fromstring(parts[f"word/{kind}s.xml"])
        assert [n.get(qn("w:type")) for n in notes] == ["separator", "continuationSeparator", "continuationNotice"]
    for name in ("word/styles.xml", "word/settings.xml", "word/theme/theme1.xml"):
        assert parts[name] == old[name]
    document = docx.Document(io.BytesIO(data))
    section = document.sections[0]
    assert section.header.paragraphs[0].text == "Letterhead" and section.footer.paragraphs[0].text == "Foot"
    assert numbers(document) == ["1."]


PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
URL = "https://xylophone.example/"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
VML = "urn:schemas-microsoft-com:vml"


def a_picture(part) -> str:
    """Relate a picture of its own to the part; its relationship id."""
    package = part.package
    count = sum(str(p.partname).startswith("/word/media/") for p in package.iter_parts())
    return part.relate_to(Part(PackURI(f"/word/media/image{count + 1}.png"), "image/png", PNG, package), RT.IMAGE)


def a_link(part, where: str) -> str:
    return part.relate_to(URL + where, RT.HYPERLINK, is_external=True)


def vml_picture(rel_id: str, fallback: bool):
    pict = f'<w:pict><v:shape style="width:9pt;height:9pt"><v:imagedata r:id="{rel_id}"/></v:shape></w:pict>'
    if fallback:
        pict = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="v"><w:t>x</w:t></mc:Choice>'
                f'<mc:Fallback>{pict}</mc:Fallback></mc:AlternateContent>')
    return parse_xml(f'<w:r {nsdecls("w", "r")} xmlns:v="{VML}">{pict}</w:r>')


def media(parts) -> list[str]:
    return [name for name in parts if name.startswith("word/media/")]


def test_a_link_and_a_picture_the_base_no_longer_uses_stay_behind():
    base = docx.Document(io.BytesIO(a_base()))
    header = base.sections[-1].header
    for part in (base.part, header.part):
        a_link(part, "gone")
        a_picture(part)
    kept = a_link(header.part, "kept")
    header.paragraphs[0]._p.append(parse_xml(
        f'<w:hyperlink {nsdecls("w", "r")} r:id="{kept}"><w:r><w:t>site</w:t></w:r></w:hyperlink>'))
    data = saved(base)
    assert len(media(parts_of(data))) == 2
    document = build.new_document(data)
    write(document, [{"text": "New"}])
    new = saved(document)
    package_check.check(new, baseline=data)
    parts = parts_of(new)
    assert media(parts) == [] and not any(b"example/gone" in part for part in parts.values())
    (link,) = docx.Document(io.BytesIO(new)).sections[0].header.paragraphs[0].hyperlinks
    assert (link.text, link.address) == ("site", URL + "kept")


def test_unused_links_of_the_notes_stay_behind():
    base = docx.Document(io.BytesIO(an_annotated_base()))
    for reltype in (RT.FOOTNOTES, RT.COMMENTS):
        a_link(base.part.part_related_by(reltype), "gone")
    parts = parts_of(saved(build.new_document(saved(base))))
    assert not any(b"xylophone" in part for part in parts.values())


def test_drop_unused_links_counts_and_keeps_what_is_used():
    document = build.new_document()
    p = document.add_paragraph()
    main = document.part
    p._p.append(vml_picture(a_picture(main), fallback=False))
    p._p.append(vml_picture(a_picture(main), fallback=True))
    used = a_link(main, "used")
    p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{used}"/>'))
    main.relate_to("other.xlsx", RT.OLE_OBJECT, is_external=True)      # unused, and of another kind
    others = len(main.rels)
    assert build.drop_unused_links(document) == 0
    a_link(main, "gone")
    a_picture(main)
    document.sections[0].header.is_linked_to_previous = False
    a_link(document.sections[0].header.part, "gone")
    assert build.drop_unused_links(document) == 3
    assert build.drop_unused_links(document) == 0
    assert len(main.rels) == others + 1      # and the header's
    data = saved(document)
    package_check.check(data)
    parts = parts_of(data)
    assert len(media(parts)) == 2 and not any(b"example/gone" in part for part in parts.values())
    # after an edit that takes the paragraph away, its link and pictures go too
    p._p.getparent().remove(p._p)
    assert build.drop_unused_links(document) == 3
    assert media(parts_of(saved(document))) == []


def test_a_base_without_comments_gets_no_comments_part():
    document = build.new_document(a_base())
    assert not [name for name in parts_of(saved(document)) if "comments" in name or "notes" in name]


def test_a_base_with_no_section_properties_still_takes_a_table():
    base = docx.Document()
    base.element.body.remove(base.element.body.sectPr)
    document = build.new_document(saved(base))
    (tbl,) = write(document, [{"type": "table", "rows": [["a", "b"]]}])
    assert document.element.body[-1] is tbl
    assert all(int(g.get(qn("w:w"))) > 0 for g in tbl.tblGrid)


def page_of(document):
    s = document.sections[0]
    return (s.page_width.twips, s.page_height.twips, s.orientation,
            *(round(m.mm) for m in (s.top_margin, s.bottom_margin, s.left_margin, s.right_margin)))


@pytest.mark.parametrize("page, expected", [
    (None, (11905, 16837, WD_ORIENT.PORTRAIT, 25, 25, 25, 25)),
    ({}, (11905, 16837, WD_ORIENT.PORTRAIT, 25, 25, 25, 25)),
    ({"size": "A4"}, (11906, 16838, WD_ORIENT.PORTRAIT, 25, 25, 25, 25)),
    ({"size": "Letter"}, (12240, 15840, WD_ORIENT.PORTRAIT, 25, 25, 25, 25)),
    ({"orientation": "landscape"}, (16837, 11905, WD_ORIENT.LANDSCAPE, 25, 25, 25, 25)),
    ({"size": "Letter", "orientation": "landscape", "margins_mm": {"top": 10, "left": 30.0}},
     (15840, 12240, WD_ORIENT.LANDSCAPE, 10, 25, 30, 25)),
    ({"orientation": "portrait", "margins_mm": {"bottom": 0, "right": 12}},
     (11905, 16837, WD_ORIENT.PORTRAIT, 25, 0, 25, 12)),
])
def test_the_page(page, expected):
    got = page_of(build.new_document(page=page))
    assert all(abs(a - b) <= 1 for a, b in zip(got[:2], expected)) and got[2:] == expected[2:]


@pytest.mark.parametrize("page, words", [
    ("A4", ["page"]),
    ({"format": "A4"}, ["format", "size"]),
    ({"size": "A3"}, ["size", "A3", "Letter"]),
    ({"size": ["A4"]}, ["size"]),
    ({"orientation": "wide"}, ["orientation", "wide"]),
    ({"margins_mm": 20}, ["margins_mm"]),
    ({"margins_mm": {"inner": 20}}, ["margins_mm", "inner", "left"]),
    ({"margins_mm": {"left": "20"}}, ["margins_mm", "left"]),
    ({"margins_mm": {"left": -1}}, ["margins_mm", "left"]),
    ({"margins_mm": {"left": True}}, ["margins_mm", "left"]),
    ({"margins_mm": {"left": 100, "right": 105}}, ["margins_mm", "left", "right"]),
    ({"orientation": "landscape", "margins_mm": {"top": 150, "bottom": 60}}, ["margins_mm", "top", "bottom"]),
])
def test_a_page_refused(page, words):
    with pytest.raises(Refused) as exc:
        build.new_document(page=page)
    assert all(word in exc.value.reason for word in words), exc.value.reason


def test_a_page_with_a_base_is_refused():
    with pytest.raises(Refused, match="the base file sets the page"):
        build.new_document(a_base(), {"size": "A4"})


def test_a_document_built_on_a_base_does_not_carry_the_base_title_or_the_names_in_it():
    source = docx.Document()
    source.add_paragraph("Old text")
    source.core_properties.title = "Agreement with Halvering Marsh"
    source.core_properties.author = "Odalys Brandt"
    source.core_properties.last_modified_by = "Odalys Brandt"
    source.core_properties.keywords = "halvering"
    buffer = io.BytesIO()
    source.save(buffer)
    document = build.new_document(buffer.getvalue())
    build.append(document, build.make(document, [{"text": "New text"}], build.Lists(document, None), []))
    out = io.BytesIO()
    document.save(out)
    with zipfile.ZipFile(io.BytesIO(out.getvalue())) as z:
        everything = b"".join(z.read(name) for name in z.namelist())
    assert b"Halvering" not in everything and b"Odalys" not in everything and b"halvering" not in everything
    assert docx.Document(io.BytesIO(out.getvalue())).core_properties.revision == 1


def test_a_document_built_on_a_base_does_not_carry_the_base_preview_picture():
    from fixtures import parts_of, rezip, simple_docx
    base = parts_of(simple_docx(["Old text"]))
    rels = base["_rels/.rels"].decode().replace(
        "</Relationships>",
        '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/'
        'thumbnail" Target="docProps/thumbnail.jpeg"/></Relationships>')
    types = base["[Content_Types].xml"].decode()
    if 'Extension="jpeg"' not in types:
        types = types.replace("</Types>", '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>')
    data = rezip(simple_docx(["Old text"]), {"_rels/.rels": rels.encode(), "[Content_Types].xml": types.encode(),
                                             "docProps/thumbnail.jpeg": b"\xff\xd8\xff\xe0 first page \xff\xd9"})
    assert "docProps/thumbnail.jpeg" in parts_of(docx_bytes(docx.Document(io.BytesIO(data))))
    document = build.new_document(data)
    build.append(document, build.make(document, [{"text": "New text"}], build.Lists(document, None), []))
    out = parts_of(docx_bytes(document))
    assert "docProps/thumbnail.jpeg" not in out and b"thumbnail" not in out["_rels/.rels"]


def docx_bytes(document) -> bytes:
    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def test_a_bookmark_or_style_called_like_a_relationship_does_not_keep_an_unused_link():
    document = build.new_document()
    p = document.add_paragraph("Text")
    gone = a_link(document.part, "gone")
    p._p.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="5" w:name="{gone}"/>'))
    p._p.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="5"/>'))
    p._p.set("{urn:unrelated}relid", gone)
    assert build.drop_unused_links(document) == 1
    assert not any(b"example/gone" in part for part in parts_of(saved(document)).values())


def test_a_picture_named_by_vml_relid_is_in_use():
    document = build.new_document()
    p = document.add_paragraph()
    used = a_picture(document.part)
    p._p.append(parse_xml(
        f'<w:r {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
        f'<w:pict><v:shape><v:imagedata o:relid="{used}"/></v:shape></w:pict></w:r>'))
    assert build.drop_unused_links(document) == 0
