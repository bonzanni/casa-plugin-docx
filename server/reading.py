"""Read the accepted body, document facts and pages of items.

Only top-level blocks have addresses. List counters run once over the whole body,
including cell paragraphs, before any filtering or paging.
"""
from __future__ import annotations

import json
import re

from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn

import headers
import inline
import numbering
import wml
from refusal import Refused


def item_elements(document) -> list:
    return list(wml.block_children(document.element.body))


def _part(document, reltype):
    try:
        return document.part.part_related_by(reltype).element
    except KeyError:
        return None


def _numbering(document):
    return numbering.Numbering(_part(document, RT.NUMBERING), document.styles.element)


def _names(styles, kind):
    default = styles.default(kind)
    return {s.style_id: s.name for s in styles if s.type == kind and s != default}


def items(document) -> list[dict]:
    paragraphs = list(wml.paragraphs(document.element.body))
    numbers = dict(zip(paragraphs, _numbering(document).compute(paragraphs)))
    styles = document.styles
    p_names = _names(styles, WD_STYLE_TYPE.PARAGRAPH)
    table_names = _names(styles, WD_STYLE_TYPE.TABLE)

    in_field = wml.starting_inside_a_field(paragraphs)

    def paragraph(p):
        item = _paragraph(p, p_names.get(p.style), numbers[p])
        if p in in_field and "field" not in item.get("has", ()) and "text" in item:
            item["has"] = sorted([*item.get("has", ()), "field"], key=inline.HAS_ORDER.index)
        return item

    result = []
    for n, block in enumerate(item_elements(document), 1):
        if block.tag == wml.W_P:
            item = paragraph(block)
        else:
            has = {}
            item = _table(block, paragraph, has)
            named = block.find(qn("w:tblPr") + "/" + qn("w:tblStyle"))
            style = None if named is None else table_names.get(named.get(wml.W_VAL))
            if style:
                item["style"] = style
            elif not _visible_border(block):
                item["borders"] = False
            if has:
                item["has"] = list(has)
        result.append({"n": n, **item})
    return result


def _paragraph(p, style, number):
    pieces, has = inline.read(p)
    if not pieces and has == ["page_break"]:
        return {"type": "page_break"}
    item = {"text": inline.to_text(pieces)}
    if style:
        item["style"] = style
    if number.numbered:
        item.update(list=number.list, level=number.level, number=number.text)
        if number.approx:
            item["number_approx"] = True
        if number.restart:
            item["restart"] = True
    if has:
        item["has"] = has
    props = p.pPr
    if props is not None:
        jc = props.find(qn("w:jc"))
        if jc is not None:
            value = jc.get(wml.W_VAL)
            if value in ("left", "center", "right", "both", "justify"):
                item["align"] = "justify" if value == "both" else value
        if wml.on_off(props.find(qn("w:keepNext"))):
            item["keep_with_next"] = True
        if wml.on_off(props.find(qn("w:pageBreakBefore"))):
            item["page_break_before"] = True
        if props.find(qn("w:sectPr")) is not None:
            item["section_break"] = True
        if change := wml.mark_change(p):
            item["change"] = change
            if item["text"] and wml.joins_next(p):
                item["joins_next"] = True
    return item


def _visible_border(table):
    borders = table.find(qn("w:tblPr") + "/" + qn("w:tblBorders"))
    return borders is not None and any(
        edge.get(wml.W_VAL) not in (None, "nil", "none") for edge in borders)


def _table(table, paragraph, has):
    together = _kept_together(table)
    cells = list(wml.table_cells(table))
    rows = [[_cell(cell, paragraph, has, together and r < len(cells)) for cell in row]
            for r, row in enumerate(cells, 1)]
    item = {"type": "table", "rows": rows}
    if together:
        item["keep_together"] = True
    return item


def _kept_together(table) -> bool:
    """The whole of what the builder writes for ``keep_together``: no row may split, and every paragraph of
    every row but the last is kept with the next. Rows that merely may not split are not a table kept on
    one page."""
    trs = table.findall(qn("w:tr"))
    if not trs or not all(wml.on_off(tr.find(qn("w:trPr") + "/" + qn("w:cantSplit"))) for tr in trs):
        return False
    keep = qn("w:pPr") + "/" + qn("w:keepNext")
    return all(wml.on_off(p.find(keep)) for tr in trs[:-1] for p in tr.iter(wml.W_P))


def _cell(cell, paragraph, has, kept=False):
    content = []
    for block in wml.block_children(cell):
        if block.tag == wml.W_TBL:
            content.append(_table(block, paragraph, has))
        else:
            item = paragraph(block)
            if kept:
                item.pop("keep_with_next", None)    # here it is how the table is kept together, said on the table
            for name in item.get("has", ()):
                has[name] = None
            if item.get("type") == "page_break":
                has["page_break"] = None
            content.append(item["text"] if item.keys() == {"text"} else item)
    if cell.vMerge not in (None, "restart"):
        return {"joined_above": True}
    if len(content) == 1 and isinstance(content[0], str):
        content = content[0]
    if cell.grid_span > 1:
        return {"span": cell.grid_span, "content": content}
    return content


def _mm(length):
    if length is None:
        return None
    value = round(length.mm, 1)
    return int(value) if value.is_integer() else value


def _size(section):
    width, height = section.page_width, section.page_height
    if width is not None and height is not None:
        short, long = sorted((width.twips, height.twips))
        for name, x, y in (("A4", 11906, 16838), ("Letter", 12240, 15840)):
            if abs(short - x) <= 20 and abs(long - y) <= 20:
                return name
    return dict(width_mm=_mm(width), height_mm=_mm(height))


def _styles(document):
    styles = document.styles
    default = styles.default(WD_STYLE_TYPE.PARAGRAPH)
    names = {s.style_id: s for s in styles if s.type == WD_STYLE_TYPE.PARAGRAPH}
    used = {}
    for p in wml.paragraphs(document.element.body):
        style = names.get(p.style, default)
        if style is not None and style.name:
            used[style.name] = None
    for style in names.values():
        if not style.hidden and style.name:
            used[style.name] = None
    return list(used)[:60]


def facts(document) -> dict:
    parts = headers.read(document)
    section = document.sections[0]
    margins = {side: _mm(getattr(section, side + "_margin")) for side in ("top", "bottom", "left", "right")}
    page = dict(size=_size(section), margins_mm=margins, sections=parts["sections"],
                orientation="landscape" if section.orientation == WD_ORIENT.LANDSCAPE else "portrait",
                different_first_page=section.different_first_page_header_footer)
    body = document.element.body
    comments = _part(document, RT.COMMENTS)
    marks = dict(comments=0 if comments is None else len(comments.findall(qn("w:comment"))),
                 tracked_changes=sum(1 for _ in body.iter(qn("w:ins"), qn("w:del"), qn("w:moveFrom"), qn("w:moveTo"))),
                 footnotes=sum(1 for _ in body.iter(qn("w:footnoteReference"), qn("w:endnoteReference"))))
    return dict(page=page, styles=_styles(document), lists=_lists(document),
                header=parts["header"], footer=parts["footer"], marks=marks)


def _lists(document) -> dict:
    """The lists worth naming to an agent: those the body uses and those someone named. A template's
    unused, unnamed definitions are left out (they still answer to ``list-<id>``); levels at the end of a
    definition that print nothing are not shown."""
    reader = _numbering(document)
    used = {number.list for number in reader.compute(list(wml.paragraphs(document.element.body)))}
    shown = {}
    for name, patterns in reader.lists().items():
        if name in used or not re.fullmatch(r"list-\d+", name):
            while patterns and not patterns[-1]:
                patterns = patterns[:-1]
            shown[name] = patterns
    return shown


def _matches(block, phrase):
    paragraphs = [block] if block.tag == wml.W_P else (
        p for row in wml.table_cells(block) for cell in row for p in wml.paragraphs(cell))
    return any(phrase in inline.plain(inline.read(p)[0]) for p in paragraphs)


def read(document, *, doc_id: str, filename: str, version: int, start: int = 1, limit: int = 100,
         contains: str | None = None) -> dict:
    if type(start) is not int or start < 1 or type(limit) is not int or not 1 <= limit <= 500:
        raise Refused("Use a starting item of at least 1 and a limit of 1 to 500 items.")
    all_items = items(document)
    result = dict(doc_id=doc_id, version=version, items_total=len(all_items), items=[], next_start=None)
    if start == 1:
        result.update(filename=filename, **facts(document))
    blocks = item_elements(document) if contains else None
    size = 0
    for item in all_items[start - 1:]:
        if blocks is not None and not _matches(blocks[item["n"] - 1], contains):
            continue
        size += len(json.dumps(item, ensure_ascii=False))
        if len(result["items"]) == limit or (result["items"] and size > 24000):
            result["next_start"] = item["n"]
            break
        result["items"].append(item)
    return result


def around(all_items: list[dict], ns, margin: int = 2) -> list[dict]:
    wanted = {k for n in ns for k in range(n - margin, n + margin + 1)}
    return [item for item in all_items if item["n"] in wanted]
