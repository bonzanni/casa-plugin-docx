"""Small shared helpers over the WordprocessingML element tree (lxml elements as python-docx parses them).

Everything that walks a document walks it here, the same way: the paragraphs and tables the file really
has, in document order, each once. python-docx's own table grid is never used for this (it gives a merged
cell once per column it spans).
"""
from __future__ import annotations

from typing import Iterator

from docx.oxml.ns import qn

W_P, W_TBL, W_TR, W_TC = qn("w:p"), qn("w:tbl"), qn("w:tr"), qn("w:tc")
W_SDT, W_SDT_CONTENT = qn("w:sdt"), qn("w:sdtContent")
W_VAL = qn("w:val")


def on_off(el) -> bool:
    """The value of an on/off element (``w:b``, ``w:isLgl`` ...): absent element is off; present with no
    ``w:val``, or with ``1``, ``true`` or ``on``, is on."""
    if el is None:
        return False
    val = el.get(W_VAL)
    return val is None or val in ("1", "true", "on")


def block_children(container) -> Iterator:
    """The paragraphs and tables directly in ``container`` (a body, a cell, a header ...), in order, looking
    through block-level content controls (``w:sdt``)."""
    for child in container:
        if child.tag in (W_P, W_TBL):
            yield child
        elif child.tag == W_SDT:
            content = child.find(W_SDT_CONTENT)
            if content is not None:
                yield from block_children(content)


def table_cells(tbl) -> Iterator[list]:
    """The rows of a table as lists of the cells (``w:tc``) the file really has, looking through row- and
    cell-level content controls."""
    for row in tbl:
        if row.tag == W_TR:
            yield list(_cells(row))
        elif row.tag == W_SDT:
            content = row.find(W_SDT_CONTENT)
            if content is not None:
                yield from table_cells(content)


def _cells(row) -> Iterator:
    for cell in row:
        if cell.tag == W_TC:
            yield cell
        elif cell.tag == W_SDT:
            content = cell.find(W_SDT_CONTENT)
            if content is not None:
                yield from _cells(content)


def paragraphs(container) -> Iterator:
    """Every paragraph in ``container`` in document order, each once: through tables (nested ones too) and
    content controls."""
    for block in block_children(container):
        if block.tag == W_P:
            yield block
        else:
            for row in table_cells(block):
                for cell in row:
                    yield from paragraphs(cell)


def mark_change(p) -> str | None:
    """Whether the paragraph's mark is a tracked change: ``"deleted"``, ``"inserted"`` or None. A mark that
    is both inserted and deleted counts as deleted."""
    ppr = p.find(qn("w:pPr"))
    rpr = None if ppr is None else ppr.find(qn("w:rPr"))
    if rpr is None:
        return None
    if rpr.find(qn("w:del")) is not None:
        return "deleted"
    if rpr.find(qn("w:ins")) is not None:
        return "inserted"
    return None


def joins_next(p) -> bool:
    """Whether accepting the changes takes this paragraph away as a paragraph of its own: its mark is a
    tracked deletion and either the next block in the same body or cell is a paragraph (it joins it), or a
    table follows and nothing of its text survives (Word then removes it; asked of Word 16). A deleted mark
    with nothing to join (the last paragraph of the body or of a cell, or text left before a table) leaves
    the paragraph standing."""
    if mark_change(p) != "deleted":
        return False
    nxt = p.getnext()
    while nxt is not None and nxt.tag not in (W_P, W_TBL, W_SDT):
        nxt = nxt.getnext()
    if nxt is None:
        return False
    return nxt.tag == W_P or (nxt.tag == W_TBL and not _text_survives(p))


_PRINTS = {qn("w:" + name) for name in (
    "t", "noBreakHyphen", "softHyphen", "tab", "br", "cr", "sym", "drawing", "pict", "object",
    "footnoteReference", "endnoteReference")}


def _text_survives(p) -> bool:
    """Whether anything that prints is left in the paragraph once changes are accepted."""
    gone = (qn("w:del"), qn("w:moveFrom"))
    for run in p.iter(qn("w:r")):
        if any(above.tag in gone for above in run.iterancestors()):
            continue
        for mark in run.iter(*_PRINTS):      # also inside mc:AlternateContent
            if mark.tag != qn("w:t") or mark.text:
                return True
    return False


def max_id(root) -> int:
    """The largest integer ``w:id`` on any element under ``root`` (0 when there is none): annotation ids
    (tracked changes, comment marks, bookmarks) share one space, and a new one must be above all of them."""
    top = 0
    for el in root.iter():
        value = el.get(qn("w:id")) if isinstance(el.tag, str) else None
        if value is not None and value.lstrip("-").isdigit():
            top = max(top, int(value))
    return top


def starting_inside_a_field(paragraph_list) -> set:
    """The paragraphs, of those given in document order, that begin inside a complex field another
    paragraph opened (the lines of a table of contents, for one): their text is a field's result, which one
    paragraph alone cannot tell. Counted from ``w:fldChar`` begin and end marks; a deleted mark counts too,
    since it is still in the file."""
    inside, depth = set(), 0
    begin_end = qn("w:fldCharType")
    for p in paragraph_list:
        if depth > 0:
            inside.add(p)
        for mark in p.iter(qn("w:fldChar")):
            kind = mark.get(begin_end)
            if kind == "begin":
                depth += 1
            elif kind == "end" and depth > 0:
                depth -= 1
    return inside
