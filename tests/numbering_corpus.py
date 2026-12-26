"""Documents that exercise Word's numbering rules, built in code (no .docx is tracked).

Each case is a list of numbering definitions and a list of paragraphs; ``build(case)`` returns the
bytes of a .docx whose paragraphs have the texts ``p0``, ``p1``, ... so that an answer read from Word
(``tests/word/harness.py``) can be matched to a paragraph by its text. The answers Word gave are stored
in ``tests/golden/numbers.json`` and are what ``numbering.py`` is tested against.
"""
from __future__ import annotations

import io

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

W = nsdecls("w")


def lvl(i, fmt="decimal", text=None, start=1, restart=None, lgl=False, pstyle=None, font=None):
    """One ``w:lvl``. ``start=None`` leaves ``w:start`` out."""
    text = f"%{i + 1}." if text is None else text
    parts = []
    if start is not None:
        parts.append(f'<w:start w:val="{start}"/>')
    parts.append(f'<w:numFmt w:val="{fmt}"/>')
    if restart is not None:
        parts.append(f'<w:lvlRestart w:val="{restart}"/>')
    if pstyle:
        parts.append(f'<w:pStyle w:val="{pstyle}"/>')
    if lgl:
        parts.append("<w:isLgl/>")
    parts.append(f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>')
    parts.append(f'<w:pPr><w:ind w:left="{709 * (i + 1)}" w:hanging="709"/></w:pPr>')
    if font:
        parts.append(f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:hint="default"/></w:rPr>')
    return f'<w:lvl w:ilvl="{i}">{"".join(parts)}</w:lvl>'


def abstract(aid, levels, name=None, extra=""):
    name_xml = f'<w:name w:val="{name}"/>' if name else ""
    return (f'<w:abstractNum {W} w:abstractNumId="{aid}"><w:multiLevelType w:val="multilevel"/>'
            f'{name_xml}{extra}{"".join(levels)}</w:abstractNum>')


def num(nid, aid, overrides=""):
    return f'<w:num {W} w:numId="{nid}"><w:abstractNumId w:val="{aid}"/>{overrides}</w:num>'


def start_override(ilvl, val):
    return f'<w:lvlOverride w:ilvl="{ilvl}"><w:startOverride w:val="{val}"/></w:lvlOverride>'


LEGAL = [lvl(0, text="%1"), lvl(1, text="%1.%2"), lvl(2, "lowerLetter", "(%3)"), lvl(3, "lowerRoman", "(%4)")]
PLAIN = [lvl(0), lvl(1, "lowerLetter"), lvl(2, "lowerRoman")]
OUTLINE = [lvl(0, text="%1."), lvl(1, text="%1.%2."), lvl(2, text="%1.%2.%3.")]

# A paragraph is (numId, ilvl) or a dict with any of: num, ilvl, style, table (True: inside a 1x1 table),
# empty (True: no text; then it cannot be matched by text and is matched by position), change ("deleted" or
# "inserted": the whole paragraph, its mark included, is a tracked deletion or insertion).
# A case may also give: styles {style name: (numId or None, ilvl or None)} (numbering carried by a style),
# new_styles {name: based-on name} (paragraph styles to add), styles_after (as styles, for the new ones),
# raw_styles [xml] (appended to the styles part).
CASES: dict[str, dict] = {
    "legal_up_and_down": {
        "defs": [abstract(90, LEGAL, name="clauses")], "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 1), (90, 2), (90, 2), (90, 3), (90, 3), (90, 2), (90, 1), (90, 0),
                  (90, 1), (90, 2), (90, 3), (90, 0), (90, 0), (90, 1)],
    },
    "skipped_levels": {
        "defs": [abstract(90, LEGAL)], "nums": [num(90, 90)],
        "paras": [(90, 1), (90, 1), (90, 0), (90, 2), (90, 3), (90, 1), (90, 3), (90, 0), (90, 3)],
    },
    "skipped_levels_outline": {
        "defs": [abstract(90, OUTLINE)], "nums": [num(90, 90)],
        "paras": [(90, 2), (90, 2), (90, 1), (90, 0), (90, 2), (90, 1), (90, 2)],
    },
    "two_nums_one_definition": {
        "defs": [abstract(90, PLAIN)], "nums": [num(90, 90), num(91, 90)],
        "paras": [(90, 0), (90, 0), (91, 0), (91, 1), (90, 0), (90, 1), (91, 1), (91, 0)],
    },
    "restart_with_override": {
        "defs": [abstract(90, PLAIN)], "nums": [num(90, 90), num(91, 90, start_override(0, 1))],
        "paras": [(90, 0), (90, 0), (90, 0), (91, 0), (91, 0), (90, 0), (91, 0), (90, 0)],
    },
    "restart_override_value_and_sublevels": {
        "defs": [abstract(90, PLAIN)],
        "nums": [num(90, 90), num(91, 90, start_override(0, 7)), num(92, 90, start_override(1, 3))],
        "paras": [(90, 0), (90, 1), (90, 1), (91, 0), (91, 1), (91, 0), (92, 1), (92, 1), (92, 0), (92, 1),
                  (90, 0), (90, 1)],
    },
    "two_restarts_in_a_row": {
        "defs": [abstract(90, [lvl(0, "upperLetter", "(%1)")])],
        "nums": [num(90, 90), num(91, 90, start_override(0, 1)), num(92, 90, start_override(0, 1))],
        "paras": [(90, 0), (90, 0), (91, 0), (91, 0), (91, 0), (92, 0), (92, 0)],
    },
    "lvl_restart": {
        "defs": [abstract(90, [lvl(0), lvl(1, "lowerLetter", restart=0), lvl(2, "lowerRoman", restart=1)])],
        "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 2), (90, 2), (90, 1), (90, 2), (90, 0), (90, 1), (90, 2), (90, 1),
                  (90, 2), (90, 0), (90, 2)],
    },
    "legal_flag": {
        "defs": [abstract(90, [lvl(0, "upperRoman", "Article %1"), lvl(1, text="%1.%2", lgl=True),
                               lvl(2, text="%1.%2.%3"), lvl(3, "lowerLetter", "%1.%4", lgl=True)])],
        "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 2), (90, 3), (90, 0), (90, 1), (90, 2), (90, 3), (90, 3)],
    },
    "letters_past_z": {
        "defs": [abstract(90, [lvl(0, "lowerLetter", "(%1)")]), abstract(91, [lvl(0, "upperLetter", "%1)")])],
        "nums": [num(90, 90), num(91, 91)],
        "paras": [(90, 0)] * 56 + [(91, 0)] * 56,
    },
    "romans": {
        "defs": [abstract(90, [lvl(0, "lowerRoman", "(%1)")]), abstract(91, [lvl(0, "upperRoman", "%1.")])],
        "nums": [num(90, 90), num(91, 91)],
        "paras": [(90, 0)] * 50 + [(91, 0)] * 50,
    },
    "roman_large_starts": {
        "defs": [abstract(90, [lvl(0, "lowerRoman", "%1", start=88)]),
                 abstract(91, [lvl(0, "upperRoman", "%1", start=398)]),
                 abstract(92, [lvl(0, "upperRoman", "%1", start=1994)]),
                 abstract(93, [lvl(0, "upperRoman", "%1", start=3998)])],
        "nums": [num(90, 90), num(91, 91), num(92, 92), num(93, 93)],
        "paras": [(90, 0)] * 13 + [(91, 0)] * 4 + [(92, 0)] * 6 + [(93, 0)] * 4,
    },
    "letters_large_starts": {
        "defs": [abstract(90, [lvl(0, "lowerLetter", "%1", start=700)]),
                 abstract(91, [lvl(0, "upperLetter", "%1", start=778)])],
        "nums": [num(90, 90), num(91, 91)],
        "paras": [(90, 0)] * 6 + [(91, 0)] * 4,
    },
    "decimal_zero_and_starts": {
        "defs": [abstract(90, [lvl(0, "decimalZero", "%1.", start=8), lvl(1, "decimalZero", "%1-%2")]),
                 abstract(91, [lvl(0, text="%1)", start=0), lvl(1, text="%1.%2)", start=5)]),
                 abstract(92, [lvl(0, text="[%1]", start=None), lvl(1, text="[%1.%2]", start=None)])],
        "nums": [num(90, 90), num(91, 91), num(92, 92)],
        "paras": [(90, 0), (90, 0), (90, 0), (90, 1), (91, 0), (91, 1), (91, 1), (91, 0), (92, 0), (92, 1),
                  (92, 1), (92, 0)],
    },
    "other_formats": {
        "defs": [abstract(90, [lvl(0, "ordinal", "%1")]), abstract(91, [lvl(0, "cardinalText", "%1")]),
                 abstract(92, [lvl(0, "ordinalText", "%1")]), abstract(93, [lvl(0, "none", "Note")]),
                 abstract(94, [lvl(0, "none", "N%1"), lvl(1, text="%1.%2")]),
                 abstract(95, [lvl(0, "bullet", "\uf0b7", font="Symbol"), lvl(1, "bullet", "o", font="Courier New"),
                               lvl(2, "bullet", "\u2013")])],
        "nums": [num(90, 90), num(91, 91), num(92, 92), num(93, 93), num(94, 94), num(95, 95)],
        "paras": [(90, 0)] * 4 + [(91, 0)] * 3 + [(92, 0)] * 3 + [(93, 0)] * 2
                 + [(94, 0), (94, 1), (94, 0), (94, 1)] + [(95, 0), (95, 1), (95, 2), (95, 0)],
    },
    "level_text_shapes": {
        "defs": [abstract(90, [lvl(0, text="Article %1"), lvl(1, text="%1.%2"), lvl(2, "lowerLetter", "%3)"),
                               lvl(3, text="%2-%4"), lvl(4, text="%5%5")])],
        "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 2), (90, 3), (90, 4), (90, 4), (90, 3), (90, 0), (90, 3), (90, 4)],
    },
    "style_numbering": {
        "defs": [abstract(90, [lvl(0, text="%1", pstyle="Heading1"), lvl(1, text="%1.%2", pstyle="Heading2"),
                               lvl(2, "lowerLetter", "(%3)")])],
        "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 1)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 2"}, (90, 2),
                  {"style": "Heading 1"}, {"style": "Heading 2", "num": 0}, {"style": "Heading 2"},
                  {"style": "Heading 1", "ilvl": 1}, {"style": "Heading 2", "ilvl": 2}, {"style": "Heading 3"},
                  {"style": "Heading 1"}],
    },
    "style_numbering_without_ilvl": {
        # the style gives only the numId; the level comes from the definition's w:pStyle
        "defs": [abstract(90, [lvl(0, text="%1", pstyle="Heading1"), lvl(1, text="%1.%2", pstyle="Heading2")])],
        "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, None), "Heading 2": (90, None)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 2"}, {"style": "Heading 1"},
                  {"style": "Heading 2"}],
    },
    "in_tables_and_empty": {
        "defs": [abstract(90, LEGAL)], "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), {"num": 90, "ilvl": 1, "table": True}, {"num": 90, "ilvl": 2, "table": True},
                  (90, 1), {"num": 90, "ilvl": 1, "empty": True}, (90, 1), {"num": 90, "ilvl": 0, "empty": True},
                  (90, 1)],
    },
    "full_level_override": {
        "defs": [abstract(90, PLAIN)],
        "nums": [num(90, 90),
                 num(91, 90, f'<w:lvlOverride w:ilvl="0">{lvl(0, "upperRoman", "§%1", start=3)}</w:lvlOverride>'),
                 num(92, 90, f'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="10"/>'
                             f'{lvl(0, "upperLetter", "%1:", start=2)}</w:lvlOverride>')],
        "paras": [(90, 0), (90, 0), (91, 0), (91, 0), (90, 0), (92, 0), (92, 0), (91, 0)],
    },
    "interleaved_lists": {
        "defs": [abstract(90, LEGAL), abstract(91, [lvl(0, "upperLetter", "(%1)")])],
        "nums": [num(90, 90), num(91, 91)],
        "paras": [(91, 0), (91, 0), (90, 0), (90, 1), (91, 0), (90, 1), (90, 0), (None, None), (90, 1), (91, 0)],
    },
    "num_id_zero_and_missing": {
        "defs": [abstract(90, PLAIN)], "nums": [num(90, 90)],
        "paras": [(90, 0), (0, 0), (90, 0), (77, 0), (90, 0), (90, 5), (90, 0)],
    },
    "override_first_used_below_its_level": {
        "defs": [abstract(90, PLAIN)], "nums": [num(90, 90), num(91, 90, start_override(0, 1))],
        "paras": [(90, 0), (90, 0), (91, 1), (91, 0), (91, 0), (90, 0), (91, 1), (91, 0)],
    },
    "level_override_without_start_override": {
        "defs": [abstract(90, PLAIN)],
        "nums": [num(90, 90),
                 num(91, 90, f'<w:lvlOverride w:ilvl="0">{lvl(0, "upperRoman", "§%1", start=7)}</w:lvlOverride>')],
        "paras": [(90, 0), (90, 0), (91, 0), (91, 0), (90, 0), (91, 0)],
    },
    "start_override_on_a_sublevel_again": {
        "defs": [abstract(90, PLAIN)], "nums": [num(90, 90), num(91, 90, start_override(1, 3))],
        "paras": [(90, 0), (91, 1), (91, 1), (90, 0), (90, 1), (91, 1), (90, 0), (91, 1), (90, 1), (90, 0),
                  (90, 1), (90, 1), (91, 1)],
    },
    "two_overriding_nums_interleaved": {
        "defs": [abstract(90, PLAIN)],
        "nums": [num(90, 90), num(91, 90, start_override(0, 1)), num(92, 90, start_override(0, 20))],
        "paras": [(90, 0), (91, 0), (92, 0), (91, 0), (92, 0), (90, 0), (92, 1), (91, 1), (92, 0)],
    },
    "style_numbering_levels_not_tied": {
        # the styles carry numId and ilvl; the definition's levels name no style
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2")])], "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 1)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 2"}, {"style": "Heading 1"},
                  {"style": "Heading 2"}],
    },
    "style_numbering_numid_only_not_tied": {
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2")])], "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, None), "Heading 2": (90, None)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 2"}, {"style": "Heading 1"}],
    },
    "style_numbering_tied_to_another_style": {
        # Heading 2 says level 2 of the definition, whose level 2 names Heading 3
        "defs": [abstract(90, [lvl(0, text="%1", pstyle="Heading1"), lvl(1, text="%1.%2", pstyle="Heading3")])],
        "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 1)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 3"}, {"style": "Heading 2"}],
    },
    "style_numbering_inherited": {
        "defs": [abstract(90, [lvl(0, text="%1", pstyle="Heading1"), lvl(1, text="%1.%2", pstyle="Heading2")])],
        "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 1)},
        "new_styles": {"Sub One": "Heading 1", "Sub Two": "Heading 2", "Sub Sub": "Sub Two"},
        "paras": [{"style": "Heading 1"}, {"style": "Sub One"}, {"style": "Sub Two"}, {"style": "Sub Sub"},
                  {"style": "Heading 2"}, {"style": "Sub One", "num": 0}, {"style": "Sub One"}],
    },
    "numbering_style_link": {
        "defs": [abstract(90, PLAIN, extra='<w:styleLink w:val="LinkedList"/>'),
                 f'<w:abstractNum {W} w:abstractNumId="91"><w:multiLevelType w:val="multilevel"/>'
                 f'<w:numStyleLink w:val="LinkedList"/></w:abstractNum>'],
        "nums": [num(90, 90), num(91, 91)],
        "raw_styles": [f'<w:style {W} w:type="numbering" w:customStyle="1" w:styleId="LinkedList">'
                       f'<w:name w:val="Linked List"/><w:pPr><w:numPr><w:numId w:val="90"/></w:numPr></w:pPr></w:style>'],
        "paras": [(91, 0), (91, 1), (90, 0), (91, 0), (91, 1), (90, 1)],
    },
    "two_styles_claim_one_level": {
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2")])], "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 0)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 1"}, {"style": "Heading 2"}],
    },
    "two_styles_claim_one_level_later_first": {
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2")])], "nums": [num(90, 90)],
        "styles": {"Heading 3": (90, 0), "Heading 2": (90, 0)},
        "paras": [{"style": "Heading 2"}, {"style": "Heading 3"}, {"style": "Heading 2"}, {"style": "Heading 3"}],
    },
    "style_numid_only_alone": {
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2")])], "nums": [num(90, 90)],
        "styles": {"Heading 2": (90, None)},
        "paras": [{"style": "Heading 2"}, {"style": "Heading 2"}, (90, 1), {"style": "Heading 2"}],
    },
    "two_styles_two_nums_one_definition": {
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2")])], "nums": [num(90, 90), num(91, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (91, 0)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 1"}, {"style": "Heading 2"}],
    },
    "style_claim_and_level_names_the_later_style": {
        "defs": [abstract(90, [lvl(0, text="%1", pstyle="Heading3"), lvl(1, text="%1.%2")])], "nums": [num(90, 90)],
        "styles": {"Heading 2": (90, 0), "Heading 3": (90, 0)},
        "paras": [{"style": "Heading 2"}, {"style": "Heading 3"}, {"style": "Heading 2"}, {"style": "Heading 3"}],
    },
    "placeholder_of_a_deeper_level": {
        "defs": [abstract(90, [lvl(0, text="%1.%2"), lvl(1, text="%1.%2.%3"), lvl(2, text="%3/%1")])],
        "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 2), (90, 1), (90, 0)],
    },
    "legal_flag_off": {
        "defs": [abstract(90, [lvl(0, "lowerLetter", "%1"),
                               lvl(1, text="%1.%2").replace("<w:lvlText", '<w:isLgl w:val="0"/><w:lvlText'),
                               lvl(2, text="%1.%2.%3").replace("<w:lvlText", '<w:isLgl w:val="true"/><w:lvlText')])],
        "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 2), (90, 0), (90, 1), (90, 2)],
    },
    "instances_alternate": {
        "defs": [abstract(90, OUTLINE)], "nums": [num(90, 90), num(91, 90)],
        "paras": [(90, 0), (91, 0), (90, 0), (91, 0)],
    },
    "instance_starts_at_seven": {
        "defs": [abstract(90, OUTLINE)], "nums": [num(90, 90), num(91, 90, start_override(0, 7))],
        "paras": [(90, 0), (90, 0), (91, 0), (90, 0), (91, 0)],
    },
    "instance_level_one_starts_at_seven_used_below_first": {
        "defs": [abstract(90, OUTLINE)], "nums": [num(91, 90, start_override(0, 7))],
        "paras": [(91, 1), (91, 0), (91, 1)],
    },
    "instance_level_two_starts_at_seven": {
        "defs": [abstract(90, OUTLINE)], "nums": [num(91, 90, start_override(1, 7))],
        "paras": [(91, 0), (91, 1), (91, 0), (91, 1), (91, 1), (91, 2), (91, 1)],
    },
    "merged_cells": {
        "defs": [abstract(90, LEGAL)], "nums": [num(90, 90)],
        "paras": [(90, 0), {"num": 90, "ilvl": 1, "table": "merged"}, (90, 1), {"num": 90, "ilvl": 1, "table": "nested"},
                  (90, 1), {"num": 90, "ilvl": 1, "sdt": True}, (90, 1)],
    },
    "tracked_marks_only": {
        # the paragraph mark alone is a tracked deletion: Word joins the paragraph to the next one
        "defs": [abstract(90, LEGAL)], "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), {"num": 90, "ilvl": 1, "change": "mark_deleted"}, (90, 1),
                  {"num": 90, "ilvl": 0, "change": "mark_deleted"}, (90, 1), (90, 1),
                  {"num": 90, "ilvl": 1, "change": "mark_deleted"}, (90, 0), (90, 1),
                  {"num": 90, "ilvl": 1, "change": "mark_inserted"}, (90, 1)],
    },
    "tracked_marks_in_a_row_and_last": {
        "defs": [abstract(90, LEGAL)], "nums": [num(90, 90)],
        "paras": [(90, 0), {"num": 90, "ilvl": 1, "change": "mark_deleted"},
                  {"num": 90, "ilvl": 2, "change": "mark_deleted"}, (90, 1), (90, 1),
                  {"num": 90, "ilvl": 0, "change": "deleted"}, {"num": 90, "ilvl": 0, "change": "mark_deleted"},
                  (90, 1), (90, 0), {"num": 90, "ilvl": 1, "change": "mark_deleted"}],
    },
    "direct_numid_with_the_styles_level": {
        "defs": [abstract(90, [lvl(0, text="%1", pstyle="Heading1"), lvl(1, text="%1.%2", pstyle="Heading2")]),
                 abstract(91, [lvl(0, "upperLetter", "%1"), lvl(1, "upperLetter", "%1-%2")])],
        "nums": [num(90, 90), num(91, 91)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 1)},
        "paras": [{"style": "Heading 1"}, {"style": "Heading 2"}, {"style": "Heading 2", "num": 91},
                  {"style": "Heading 1", "num": 91}, {"style": "Heading 2", "num": 91}, {"style": "Heading 2"}],
    },
    "override_where_the_level_never_restarts": {
        "defs": [abstract(90, [lvl(0), lvl(1, "lowerLetter", restart=0)])],
        "nums": [num(90, 90), num(91, 90, start_override(1, 5))],
        "paras": [(90, 0), (90, 1), (91, 1), (91, 1), (91, 0), (91, 1), (90, 0), (90, 1), (91, 0), (91, 1)],
    },
    "restart_after_a_named_level_and_out_of_range": {
        "defs": [abstract(90, [lvl(0), lvl(1, text="%1.%2."), lvl(2, text="%1.%2.%3.", restart=5),
                               lvl(3, text="%1.%2.%3.%4.", restart=2)])],
        "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), (90, 2), (90, 3), (90, 2), (90, 3), (90, 1), (90, 2), (90, 3), (90, 0),
                  (90, 3), (90, 2), (90, 1), (90, 3)],
    },
    "overridden_parent_met_through_a_child": {
        "defs": [abstract(90, OUTLINE)],
        "nums": [num(90, 90),
                 num(91, 90, f'<w:lvlOverride w:ilvl="0">{lvl(0, "upperRoman", "%1.", start=4)}</w:lvlOverride>'),
                 num(92, 90, start_override(0, 9))],
        "paras": [(91, 1), (91, 0), (91, 1), (90, 0), (92, 1), (92, 0)],
    },
    "styles_derived_from_a_loser_and_level_only": {
        "defs": [abstract(90, [lvl(0, text="%1"), lvl(1, text="%1.%2"), lvl(2, "lowerLetter", "(%3)")])],
        "nums": [num(90, 90)],
        "styles": {"Heading 1": (90, 0), "Heading 2": (90, 0), "Heading 3": (None, 2)},
        "new_styles": {"From Loser": "Heading 2", "From Winner Deeper": "Heading 1"},
        "styles_after": {"From Winner Deeper": (None, 1)},
        "paras": [{"style": "Heading 1"}, {"style": "From Loser"}, {"style": "From Winner Deeper"},
                  {"style": "Heading 3"}, {"style": "Heading 3", "num": 90}, {"style": "Heading 1"}],
    },
    "missing_format_text_and_zero_starts": {
        "defs": [abstract(90, [lvl(0).replace('<w:numFmt w:val="decimal"/>', "")]),
                 abstract(91, [lvl(0).replace('<w:lvlText w:val="%1."/>', "")]),
                 abstract(92, [lvl(0, "lowerLetter", "%1)", start=0)]),
                 abstract(93, [lvl(0, "lowerRoman", "%1)", start=0)]),
                 abstract(94, [lvl(0, "upperRoman", "%1)", start=None)]),
                 abstract(95, [lvl(0, "upperLetter", "%1)", start=None)])],
        "nums": [num(90, 90), num(91, 91), num(92, 92), num(93, 93), num(94, 94), num(95, 95)],
        "paras": [(90, 0), (90, 0), (91, 0), (91, 0), (92, 0), (92, 0), (93, 0), (93, 0), (94, 0), (94, 0),
                  (95, 0), (95, 0)],
    },
    "letters_second_wrap": {
        "defs": [abstract(90, [lvl(0, "lowerLetter", "%1", start=1559)]),
                 abstract(91, [lvl(0, "lowerLetter", "%1", start=808)])],
        "nums": [num(90, 90), num(91, 91)],
        "paras": [(90, 0)] * 4 + [(91, 0)] * 2,
    },
    "tracked_paragraphs": {
        "defs": [abstract(90, LEGAL)], "nums": [num(90, 90)],
        "paras": [(90, 0), (90, 1), {"num": 90, "ilvl": 1, "change": "deleted"}, (90, 1),
                  {"num": 90, "ilvl": 1, "change": "inserted"}, (90, 1), {"num": 90, "ilvl": 0, "change": "deleted"},
                  (90, 1), (90, 0)],
    },
}

_CHANGE = 'w:id="{id}" w:author="Tester" w:date="2026-12-25T12:00:00Z"'


def _track(p, kind: str, ident: int) -> None:
    """Make the whole paragraph ``p``, its mark included, a tracked insertion or deletion."""
    tag = "w:ins" if kind.endswith("inserted") else "w:del"
    if not kind.startswith("mark_"):
        wrapper = parse_xml(f'<{tag} {W} {_CHANGE.format(id=ident)}/>')
        for r in list(p._p.findall(qn("w:r"))):
            if kind == "deleted":
                for t in r.findall(qn("w:t")):
                    t.tag = qn("w:delText")
            wrapper.append(r)
        p._p.append(wrapper)
    ppr = p._p.get_or_add_pPr()
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = parse_xml(f'<w:rPr {W}/>')
        ppr.append(rpr)     # w:rPr is last in w:pPr but for w:sectPr and w:pPrChange, which these paragraphs lack
    rpr.insert(0, parse_xml(f'<{tag} {W} {_CHANGE.format(id=ident + 1)}/>'))


def _numbering_root(doc):
    return doc.part.numbering_part.element


def build(case: dict) -> bytes:
    doc = Document()
    root = _numbering_root(doc)
    first_num = root.find(qn("w:num"))
    for xml in case["defs"]:
        el = parse_xml(xml)
        if first_num is not None:
            first_num.addprevious(el)
        else:
            root.append(el)
    for xml in case["nums"]:
        root.append(parse_xml(xml))
    for style_name, (nid, ilvl) in case.get("styles", {}).items():
        ppr = doc.styles[style_name].element.get_or_add_pPr()
        num_pr = ppr.get_or_add_numPr()
        if ilvl is not None:
            num_pr.get_or_add_ilvl().val = ilvl
        if nid is not None:
            num_pr.get_or_add_numId().val = nid
    for name, based_on in case.get("new_styles", {}).items():
        doc.styles.add_style(name, 1).base_style = doc.styles[based_on]
    for style_name, (nid, ilvl) in case.get("styles_after", {}).items():
        num_pr = doc.styles[style_name].element.get_or_add_pPr().get_or_add_numPr()
        if ilvl is not None:
            num_pr.get_or_add_ilvl().val = ilvl
        if nid is not None:
            num_pr.get_or_add_numId().val = nid
    for xml in case.get("raw_styles", []):
        doc.styles.element.append(parse_xml(xml))
    for i, spec in enumerate(case["paras"]):
        if isinstance(spec, tuple):
            spec = {"num": spec[0], "ilvl": spec[1]}
        text = "" if spec.get("empty") else f"p{i}"
        if spec.get("table") == "merged":       # one cell across two columns, then one across two rows
            table = doc.add_table(rows=3, cols=2)
            table.cell(0, 0).merge(table.cell(0, 1))
            table.cell(1, 0).merge(table.cell(2, 0))
            p = table.cell(0, 0).paragraphs[0]
            p.text = text
        elif spec.get("table") == "nested":
            inner = doc.add_table(rows=1, cols=1).rows[0].cells[0].add_table(rows=1, cols=1)
            p = inner.rows[0].cells[0].paragraphs[0]
            p.text = text
        elif spec.get("table"):
            table = doc.add_table(rows=1, cols=1)
            p = table.rows[0].cells[0].paragraphs[0]
            p.text = text
        elif spec.get("sdt"):                   # a paragraph inside a block-level content control
            p = doc.add_paragraph(text)
            sdt = parse_xml(f'<w:sdt {W}><w:sdtPr/><w:sdtContent/></w:sdt>')
            p._p.addprevious(sdt)
            sdt[1].append(p._p)
        else:
            p = doc.add_paragraph(text, style=spec.get("style"))
        if spec.get("num") is not None or spec.get("ilvl") is not None:
            num_pr = p._p.get_or_add_pPr().get_or_add_numPr()
            if spec.get("ilvl") is not None:
                num_pr.get_or_add_ilvl().val = spec["ilvl"]
            if spec.get("num") is not None:
                num_pr.get_or_add_numId().val = spec["num"]
        if spec.get("change"):
            _track(p, spec["change"], 900 + 2 * i)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()
