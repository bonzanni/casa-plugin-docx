"""The edits of one ``edit_docx`` call, applied to a document in memory, optionally as tracked changes.

This is the one module that removes or rewrites what a person wrote. ``apply`` works a call in four steps:
check every edit, insert, rewrite in the order given, delete.

Guarantees:

- Every ``n`` means the item of the version read, whatever the other edits of the call do: the items are
  looked up once, before the first change, and held as elements.
- Nothing is changed before the check has passed for every edit. A refusal that only shows while applying
  (a second match, a list a block cannot join, two tables that touch) leaves the document changed halfway:
  **the caller discards the document** on any refusal, so there is no copy-and-swap here.
- An edit changes only the items it names. The one exception is an anchor moved into a neighbour, and the
  report counts those (``anchors_moved``).
- Comments and bookmarks are never removed: their anchors are moved into the nearest paragraph that stays.
- Whatever a rewrite or a removal loses beyond the text itself is named in the report (``dropped``), and
  so is every item with a comment or a tracked change that was rewritten or removed (``touched_marks``).

Nothing here saves or stores a file.
"""
from __future__ import annotations

import copy
from contextlib import contextmanager
from dataclasses import dataclass, field
from itertools import takewhile

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import build
import headers
import inline
import reading
import tracked
import wml
from inline import (W_BR, W_COMMENT_REFERENCE, W_CR, W_FLD_CHAR, W_FLD_CHAR_TYPE, W_NO_BREAK_HYPHEN, W_PPR, W_R,
                    W_RPR, W_RPR_CHANGE, W_T, W_TAB, W_TYPE, XML_SPACE)
from numbering import Numbering
from refusal import Refused

W_ID, W_INS, W_NUM_PR, W_SECT_PR, W_TC_PR = (qn(f"w:{name}") for name in ("id", "ins", "numPr", "sectPr", "tcPr"))
W_AUTHOR = qn("w:author")

_SET = ("style", "list", "level", "restart", "align", "keep_with_next", "page_break_before")
_KEYS = {       # op: (the keys it needs, the keys it may have)
    "insert": (("blocks",), ("after", "before", "at")),
    "replace": (("n",), ("text", "block")),
    "delete": (("n",), ("to",)),
    "set": (("n",), _SET),
    "replace_text": (("find", "with"), ("n", "all", "headers")),
    "set_cell": (("n", "row", "col"), ("text", "blocks")),
    "set_header": (("text",), ("pages",)),
    "set_footer": (("text",), ("pages",)),
}
_MARKS = ("comment", "change")      # the kinds of `has` that are someone's review
_STARTS = {qn("w:commentRangeStart"), qn("w:bookmarkStart")}
_ENDS = {qn("w:commentRangeEnd"), qn("w:bookmarkEnd")}


@dataclass
class _Call:
    """One call: the version read, and what the call has done so far."""
    document: object
    body: object
    items: list                 # the items of the version read; item n is items[n - 1]
    numbers: dict               # item -> n
    in_field: set = field(init=False)   # the paragraphs of the version read that begin inside a field
    ids: tracked.Ids = field(init=False)    # new w:id values, above every id of the package
    marker: tracked.Marker | None = None
    lists: object = None        # build.Lists, made once the check has passed
    after: dict = field(default_factory=dict)       # n -> the last block this call put after item n
    changed: list = field(default_factory=list)     # items written or changed
    tables: list = field(default_factory=list)      # tables this call made
    dropped: dict = field(default_factory=dict)     # n, or the name of a header or footer part -> kinds
    touched: dict = field(default_factory=dict)     # n -> kinds
    replaced: list = field(default_factory=list)
    rewords: bool = False       # the check has met a replace_text: a later edit may find another text
    moved: int = 0
    deleted: int = 0

    def __post_init__(self):
        self.in_field = _in_field(self.body)
        self.ids = tracked.Ids(self.document)


def apply(document, edits: list, *, lists: dict | None = None, track: dict | None = None) -> dict:
    """Apply the edits of one call to ``document`` (python-docx) and return the report::

        {"elements": [...],     the items written or changed, as elements now in the body, in document order
         "dropped": [{"n": 12, "what": ["link"]}, {"part": "footer.first", "what": ["unused text"]}],
         "touched_marks": [{"n": 12, "what": ["comment", "change"]}],
         "anchors_moved": 2,
         "replace_text": [{"find": "...", "count": 3, "skipped": 0}],      one per replace_text edit, in order
         "deleted": 2,
         "tracked": {"author": "...", "changes": 4}}

    A key with nothing to say is left out, ``elements`` aside. Every ``n`` in it is of the version read.
    Raises ``Refused``; the caller then discards the document, which may be changed halfway."""
    items = reading.item_elements(document)
    call = _Call(document, document.element.body, items, {item: n for n, item in enumerate(items, 1)})
    if track is not None:
        if (not isinstance(track, dict) or set(track) != {"author"}
                or not isinstance(track["author"], str) or not track["author"].strip()):
            raise Refused("Give track just one key, author, with a non-empty name.")
        call.marker = tracked.Marker(document, track["author"], ids=call.ids)
    _check(call, edits)
    call.lists = build.Lists(document, lists)
    open_fields = _open_fields(call.body)
    revisions = {el: n for n, item in enumerate(items, 1) for el in item.iter("*") if el.get(W_AUTHOR) is not None}
    for step in _STEPS:
        for k, edit in enumerate(edits, 1):
            if edit["op"] in step:
                with _at(k, edit):
                    step[edit["op"]](call, edit)
    _delete(call, edits)
    _refuse_touching_tables(call)
    for revision, n in revisions.items():
        # the floor under what each edit reports: no revision someone made leaves the document unnamed
        if all(above is not call.body for above in revision.iterancestors()):
            _note(call.dropped, n, ["change"])
            _note(call.touched, n, ["change"])
    if _open_fields(call.body) > open_fields:
        raise Refused("the edits take away the end of a field that runs over several paragraphs, such as a "
                      "table of contents, and leave its start; Word would then show the field's code as text. "
                      "Delete or replace all the items of the field in one call, or leave them.")
    return _report(call)


_GONE = {qn("w:del"), qn("w:moveFrom")}


def _open_fields(body) -> int:
    """Field starts left without an end, in the text as it reads once tracked changes are accepted. Word 16,
    asked: an end without a start is ignored (so it closes nothing here either); a start without an end
    shows the field's code as text."""
    count = 0
    for mark in body.iter(W_FLD_CHAR):
        if not any(above.tag in _GONE for above in mark.iterancestors()):
            kind = mark.get(W_FLD_CHAR_TYPE)
            count = count + 1 if kind == "begin" else max(0, count - 1) if kind == "end" else count
    return count


def _report(call: _Call) -> dict:
    changed = set(call.changed)
    report = {"elements": [item for item in reading.item_elements(call.document) if item in changed]}
    numbered = sorted(key for key in call.dropped if isinstance(key, int))
    parts = [key for key in call.dropped if not isinstance(key, int)]
    said = {
        "dropped": [{"n": n, "what": call.dropped[n]} for n in numbered]
                   + [{"part": part, "what": call.dropped[part]} for part in parts],
        "touched_marks": [{"n": n, "what": call.touched[n]} for n in sorted(call.touched)],
        "anchors_moved": call.moved,
        "replace_text": call.replaced,
        "deleted": call.deleted,
    }
    report.update({key: value for key, value in said.items() if value})
    if call.marker:
        report["tracked"] = {"author": call.marker.author, "changes": call.marker.changes}
    return report


def _note(noted: dict, key, kinds) -> None:
    """Add ``kinds`` to what is noted for an item or a part, each once, in the order found."""
    new = [kind for kind in dict.fromkeys(kinds) if kind not in noted.get(key, ())]
    if new:
        noted.setdefault(key, []).extend(new)


def _lost(call: _Call, n: int, old: list, new=(), kept=()) -> None:
    """Report what was taken out of item n: ``old`` is what that held, ``new`` what stands there now, and
    ``kept`` what the item holds in what was left as it was (the mark of a paragraph that got a new text).
    A comment is never lost: its anchors are kept; it is named as touched."""
    _note(call.dropped, n, [kind for kind in old if kind not in new and kind != "comment"])
    _note(call.touched, n, [kind for kind in (*old, *kept) if kind in _MARKS])


# ---------------------------------------------------------------- step 1: the check

@contextmanager
def _at(k: int, edit):
    """Put the edit it came from, counted from 1, in front of a refusal."""
    op = edit.get("op") if isinstance(edit, dict) else None
    where = f"edit {k} ({op})" if isinstance(op, str) and op in _KEYS else f"edit {k}"
    try:
        yield
    except Refused as exc:
        raise Refused(f"{where}: {exc.reason}") from None


def _check(call: _Call, edits) -> None:
    """Refuse everything that can be known from the version read, before the first change."""
    if not isinstance(edits, list) or not edits:
        raise Refused('edits must be a list of at least one edit, each an object such as {"op": "delete", "n": 3}.')
    for k, edit in enumerate(edits, 1):
        with _at(k, edit):
            _check_shape(edit)
            if call.marker and (edit["op"].startswith("set") or "block" in edit):
                raise Refused(tracked.UNSUPPORTED)
            _CHECKS[edit["op"]](call, edit)
    _check_together(edits)


def _check_shape(edit) -> None:
    if not isinstance(edit, dict):
        raise Refused(f'an edit is an object with an op, such as {{"op": "delete", "n": 3}}, not {edit!r}.')
    op = edit.get("op")
    if not isinstance(op, str) or op not in _KEYS:
        what = f"the op {op!r} is not known" if "op" in edit else "it has no op"
        raise Refused(f"{what}. Known: {', '.join(_KEYS)}.")
    needed, allowed = _KEYS[op]
    takes = f"A {op} takes: {', '.join(needed + allowed)}."
    for key in edit:
        if key != "op" and key not in needed + allowed:
            raise Refused(f"the key {key!r} is not known. {takes}")
    for key in needed:
        if key not in edit:
            raise Refused(f"the key {key!r} is missing. {takes}")


def _check_together(edits: list) -> None:
    """An item the call deletes or replaces with a block is named by no other edit but an insert; an item
    gets a new text once."""
    removers = {}
    for k, edit in enumerate(edits, 1):
        if edit["op"] == "delete" or "block" in edit:
            for n in _named(edit):
                removers.setdefault(n, k)
    texts = {}
    for k, edit in enumerate(edits, 1):
        with _at(k, edit):
            for n in _named(edit):
                by = removers.get(n, k)
                if by != k:
                    raise Refused(f"item {n} is removed by edit {by} ({edits[by - 1]['op']}) of the same call. An "
                                  f"item that a call deletes or replaces with a block can be named by no other "
                                  f"edit of that call but an insert.")
                if edit["op"] == "replace" and "text" in edit and texts.setdefault(n, k) != k:
                    raise Refused(f"item {n} already gets a new text from edit {texts[n]} of the same call. Give "
                                  f"it one text.")


def _named(edit: dict):
    """The items an edit names, an insert aside: it only stands next to one."""
    if edit["op"] == "delete":
        return range(edit["n"], edit.get("to", edit["n"]) + 1)
    return (edit["n"],) if edit["op"] != "insert" and "n" in edit else ()


def _item(call: _Call, n):
    if type(n) is not int or not 1 <= n <= len(call.items):
        has = f"items 1 to {len(call.items)}" if call.items else "no items"
        raise Refused(f"there is no item {n!r}; the version read has {has}.")
    return call.items[n - 1]


def _text_paragraph(call: _Call, n, for_a_table: str, for_a_page_break: str):
    """Item n, which must be a paragraph with text: neither a table nor a page break."""
    item = _item(call, n)
    if item.tag == wml.W_TBL:
        raise Refused(f"item {n} is a table; {for_a_table}.")
    if _is_page_break(item):
        raise Refused(f"item {n} is a page break; {for_a_page_break}.")
    return item


def _one_of(edit: dict, *keys: str) -> str:
    given = [key for key in keys if key in edit]
    if len(given) != 1:
        raise Refused(f"needs exactly one of {', '.join(keys)}{', not ' + ' and '.join(given) if given else ''}.")
    return given[0]


def _check_text(text) -> None:
    if not isinstance(text, str):
        raise Refused(f"the key 'text' must be a text, not {text!r}.")
    inline.parse(text)


def _check_flag(edit: dict, key: str) -> None:
    if type(edit.get(key, False)) is not bool:
        raise Refused(f"the key {key!r} must be true or false, not {edit[key]!r}.")


def _check_blocks(call: _Call, blocks) -> None:
    if not isinstance(blocks, list) or not blocks:
        raise Refused("the key 'blocks' must be a list of at least one block.")
    build.check_blocks(call.document, blocks)


def _check_block(call: _Call, block) -> None:
    try:
        build.check_blocks(call.document, [block])
    except Refused as exc:
        raise Refused(exc.reason.removeprefix("block 1: ")) from None


def _refuse_section_break(n: int, item) -> None:
    if item.tag == wml.W_P and item.find(f"{W_PPR}/{W_SECT_PR}") is not None:
        raise Refused(f"item {n} ends a section of the document; this plugin does not remove section breaks. "
                      f"Leave it, or give it a new text with a replace.")


def _check_insert(call: _Call, edit: dict) -> None:
    where = _one_of(edit, "after", "before", "at")
    if where != "at":
        _item(call, edit[where])
    elif edit["at"] not in ("start", "end"):
        raise Refused(f"the key 'at' is \"start\" or \"end\", not {edit['at']!r}.")
    _check_blocks(call, edit["blocks"])
    if call.marker and any(b.get("type", "paragraph") != "paragraph" for b in edit["blocks"]):
        raise Refused(tracked.UNSUPPORTED)


def _check_replace(call: _Call, edit: dict) -> None:
    n = edit["n"]
    if _one_of(edit, "text", "block") == "text":
        p = _text_paragraph(call, n, "use set_cell, or replace with a block", "replace it with a block")
        _check_text(edit["text"])
        same = inline.to_text(inline.read(p)[0]) == inline.to_text(inline.parse(edit["text"]))
        if call.marker and (call.rewords or not same):
            # the same text changes nothing, unless an earlier replace_text of the call changes it first
            tracked.check_deletion(p, mark=False, where=f"item {n}")
    else:
        _refuse_section_break(n, _item(call, n))
        _check_block(call, edit["block"])


def _check_delete(call: _Call, edit: dict) -> None:
    n, to = edit["n"], edit.get("to", edit["n"])
    _item(call, n)
    if type(to) is int and to < n:
        raise Refused(f"the key 'to' is the last item to delete, {n} or more, not {to}.")
    _item(call, to)
    for k in range(n, to + 1):
        item = call.items[k - 1]
        _refuse_section_break(k, item)
        if call.marker:
            if item.tag != wml.W_P or _is_page_break(item):
                raise Refused(tracked.UNSUPPORTED)
            if k == len(call.items):
                raise Refused("the last paragraph of a document cannot be deleted as a tracked change; "
                              "delete its text with replace instead.")
            tracked.check_deletion(item, where=f"item {k}")


def _check_set(call: _Call, edit: dict) -> None:
    _text_paragraph(call, edit["n"], "set works on a paragraph", "set works on a paragraph")
    given = {key: edit[key] for key in _SET if key in edit}
    if not given:
        raise Refused(f"names nothing to set. A set takes any of: {', '.join(_SET)}.")
    _check_flag(edit, "restart")
    if "list" in given and given["list"] is None and ("level" in given or given.get("restart")):
        raise Refused('"list": null takes the paragraph out of its list; leave out level and restart.')
    # a set says what a paragraph block says, null for no list and no alignment aside; restart is checked
    # above, since a paragraph already in a list can restart it without naming it
    _check_block(call, {key: value for key, value in given.items()
                        if key != "restart" and not (value is None and key in ("list", "align"))})


def _check_replace_text(call: _Call, edit: dict) -> None:
    call.rewords = True
    if not isinstance(edit["find"], str) or not edit["find"]:
        raise Refused(f"the key 'find' must be the text to look for, not {edit['find']!r}.")
    _literal(edit["with"])
    if "n" in edit:
        _item(call, edit["n"])
    _check_flag(edit, "all")
    _check_flag(edit, "headers")
    if edit.get("headers") and "n" in edit:
        raise Refused('"headers": true looks in the whole document; leave out n, or leave out headers.')


def _check_set_cell(call: _Call, edit: dict) -> None:
    n = edit["n"]
    if _item(call, n).tag != wml.W_TBL:
        raise Refused(f"item {n} is not a table; set_cell writes one cell of a table.")
    _cell(call.items[n - 1], edit["row"], edit["col"])
    if _one_of(edit, "text", "blocks") == "text":
        _check_text(edit["text"])
        return
    _check_blocks(call, edit["blocks"])
    if any(block.get("type", "paragraph") != "paragraph" for block in edit["blocks"]):
        raise Refused("the blocks of a cell are paragraph blocks only.")


def _check_header(call: _Call, edit: dict) -> None:
    _check_text(edit["text"])
    if edit.get("pages", "all") not in ("all", *headers.KINDS):
        raise Refused(f"the key 'pages' is one of all, {', '.join(headers.KINDS)}, not {edit['pages']!r}.")


_CHECKS = {"insert": _check_insert, "replace": _check_replace, "delete": _check_delete, "set": _check_set,
           "replace_text": _check_replace_text, "set_cell": _check_set_cell, "set_header": _check_header,
           "set_footer": _check_header}


# ---------------------------------------------------------------- what an item is and holds

def _paragraphs(item) -> list:
    """The paragraphs of an item: itself, or every paragraph of the table."""
    if item.tag == wml.W_P:
        return [item]
    return [p for row in wml.table_cells(item) for cell in row for p in wml.paragraphs(cell)]


def _has(paragraphs) -> list[str]:
    """The kinds of thing the content of new paragraphs holds beyond its text (``inline.read``), each once."""
    kinds = {}
    for p in paragraphs:
        kinds.update(dict.fromkeys(inline.read(p)[1]))
    return list(kinds)


def _is_page_break(item) -> bool:
    return item.tag == wml.W_P and inline.read(item) == ([], ["page_break"])


def _in_field(container) -> set:
    """The paragraphs of a body, a header or a footer that begin inside a field another paragraph opened."""
    return wml.starting_inside_a_field(list(wml.paragraphs(container)))


def _revised(elements, apart=None) -> bool:
    """Whether someone's tracked revision is among the elements or inside them, what is inside ``apart``
    aside. In the parts that hold a document's text every revision element names its author (an insertion,
    a deletion, a move, a change of the properties of a run, a paragraph, a section, a table, a row or a
    cell, an inserted, deleted or merged row or cell, a change of numbering, a conflict) and nothing else
    does, so the kinds are not listed here."""
    for root in elements:
        if isinstance(root.tag, str):
            for el in root.iter("*"):
                if el.get(W_AUTHOR) is not None and all(above is not apart for above in el.iterancestors()):
                    return True
    return False


def _mark(p) -> list[str]:
    """What a paragraph holds in its own properties, which stay when it gets a new text: someone's tracked
    insertion or deletion of the paragraph, or tracked change of its properties or of its mark's look."""
    return ["change"] if _revised(p.findall(W_PPR)) else []


def _content(call: _Call, p) -> list[str]:
    """What the content of a paragraph of the version read holds beyond its text. A page break is its page
    break and holds nothing more; the line of a field that spans paragraphs (a table of contents) holds a
    field, though it has neither of the field's ends."""
    kinds = set() if _is_page_break(p) else set(inline.read(p)[1])
    if p in call.in_field:
        kinds.add("field")
    if _revised(child for child in p if child.tag != W_PPR):
        kinds.add("change")     # also a revision the reading has no name for
    return sorted(kinds, key=inline.HAS_ORDER.index)


def _held(call: _Call, paragraphs, whole=(), keeps=None) -> list[str]:
    """What is lost with the paragraphs, each kind once: what their content holds and what their own
    properties hold, the properties of ``keeps`` aside, a paragraph that stays and only gets a new text.
    ``whole`` is the elements that go as a whole (an item, what a cell held): a tracked revision anywhere
    in them is lost too, in the properties of a table, a row or a cell as well."""
    kinds = {}
    for p in paragraphs:
        mark = [] if p is keeps else _mark(p)
        kinds.update(dict.fromkeys(sorted({*_content(call, p), *mark}, key=inline.HAS_ORDER.index)))
    if _revised(whole, apart=None if keeps is None else keeps.find(W_PPR)):
        kinds.setdefault("change")
    return list(kinds)


def _cell(table, row, col):
    """The cell of a table by row and place in the row, both from 1, as the reading lists them."""
    rows = list(wml.table_cells(table))
    if type(row) is not int or not 1 <= row <= len(rows):
        raise Refused(f"the table has no row {row!r}; its rows are 1 to {len(rows)}.")
    cells = rows[row - 1]
    if type(col) is not int or not 1 <= col <= len(cells):
        raise Refused(f"row {row} has no cell {col!r}; its cells are 1 to {len(cells)}.")
    if cells[col - 1].vMerge not in (None, "restart"):
        raise Refused(f"cell {col} of row {row} is joined to the cell above it, which shows instead of it. "
                      f"Write the cell at the top of the join.")
    return cells[col - 1]


def _before(call: _Call, element) -> list:
    """The paragraphs of the body that come before ``element``, a paragraph that is in the body."""
    return list(takewhile(lambda p: p is not element, wml.paragraphs(call.body)))


# ---------------------------------------------------------------- anchors

def _take_anchors(sources) -> tuple[list, list]:
    """Take every anchor of a comment or a bookmark out of ``sources``, elements whose content the caller
    then removes: the starts and the ends (range ends and reference runs), each in document order and each
    with the paragraph it was in. A run that holds a comment reference and more is split first, and what
    is left of it stays behind as ordinary content."""
    starts, ends = [], []
    for source in sources:
        for el in list(source.iter(*_STARTS, *_ENDS, W_R)):
            if el.tag == W_R and el.find(W_COMMENT_REFERENCE) is None:
                continue
            was_in = next(el.iterancestors(wml.W_P), None)
            if el.tag == W_R:
                el = _reference_alone(el)
            if el.getparent() is not None:
                el.getparent().remove(el)
            el.tail = None
            (starts if el.tag in _STARTS else ends).append((el, was_in))
    return starts, ends


def _reference_alone(r):
    """A run that holds the comment references of ``r`` and nothing else: ``r`` itself, or a new run with
    the same properties."""
    if all(child.tag in (W_RPR, W_COMMENT_REFERENCE) for child in r):
        return r
    alone = OxmlElement("w:r")
    rpr = r.find(W_RPR)
    if rpr is not None:
        alone.append(copy.deepcopy(rpr))
    alone.extend(r.findall(W_COMMENT_REFERENCE))
    return alone


def _put_anchors(call: _Call, taken: tuple[list, list], p) -> None:
    """Put the anchors taken into paragraph ``p``: the starts directly after its properties and the starts
    already there, the ends at its end, so that each range covers all of the paragraph's content."""
    starts, ends = taken
    ppr = p.find(W_PPR)
    at = 0 if ppr is None else p.index(ppr) + 1
    while at < len(p) and p[at].tag in _STARTS:
        at += 1
    for k, (el, _) in enumerate(starts):
        p.insert(at + k, el)
    for el, _ in ends:
        p.append(el)
    call.moved += sum(was_in is not p for _, was_in in starts + ends)


# ---------------------------------------------------------------- step 2: inserts

def _build_at(call: _Call, blocks: list, put) -> list:
    """The elements of ``blocks``, put where ``put`` puts an element. A marker goes there first: what
    stands before it is what the new paragraphs follow when they join a list."""
    marker = OxmlElement("w:p")
    put(marker)
    try:
        new = build.make(call.document, blocks, call.lists, _before(call, marker))
        for element in new:
            marker.addprevious(element)
    finally:
        marker.getparent().remove(marker)
    return new


def _new_items(call: _Call, blocks: list, put) -> list:
    new = _build_at(call, blocks, put)
    if call.marker:
        for p in new:
            tracked.mark_inserted(p, call.marker)
    call.changed.extend(new)
    call.tables.extend(element for element in new if element.tag == wml.W_TBL)
    return new


def _insert(call: _Call, edit: dict) -> None:
    blocks = edit["blocks"]
    if "after" in edit:
        n = edit["after"]
        call.after[n] = _new_items(call, blocks, call.after.get(n, call.items[n - 1]).addnext)[-1]
    elif "before" in edit or (edit["at"] == "start" and call.items):
        _new_items(call, blocks, call.items[edit.get("before", 1) - 1].addprevious)
    else:
        _new_items(call, blocks, lambda marker: build.append(call.document, [marker]))


# ---------------------------------------------------------------- step 3: rewrites, in the order given

def _rewrite(call: _Call, p, pieces: list, sources=None) -> None:
    """New content for paragraph ``p``, which keeps its properties and the anchors found in ``sources``
    (itself, or the whole content it stands for)."""
    runs = inline.new_runs(pieces, inline.base_properties(p))
    taken = _take_anchors(sources or [p])
    for child in list(p):
        if child.tag != W_PPR:
            p.remove(child)
    p.extend(runs)
    _put_anchors(call, taken, p)


def _replace(call: _Call, edit: dict) -> None:
    n = edit["n"]
    item = call.items[n - 1]
    if "text" in edit:
        old = _content(call, item)
        pieces = inline.parse(edit["text"])
        if call.marker:
            if inline.to_text(inline.read(item)[0]) == inline.to_text(pieces):
                return
            tracked.replace_paragraph(item, pieces, call.marker)
            _note(call.touched, n, [kind for kind in (*old, *_mark(item)) if kind in _MARKS])
        else:
            _rewrite(call, item, pieces)
            _lost(call, n, old, inline.read(item)[1], _mark(item))
        call.changed.append(item)
        return
    old = _held(call, _paragraphs(item), [item])
    (new,) = _new_items(call, [edit["block"]], item.addprevious)
    _put_anchors(call, _take_anchors([item]), _paragraphs(new)[0])
    item.getparent().remove(item)
    _lost(call, n, old, _has(_paragraphs(new)))


def _set(call: _Call, edit: dict) -> None:
    p = call.items[edit["n"] - 1]
    # a paragraph block with the same style and alignment says how they are written
    (made,) = build.make(call.document, [{key: edit[key] for key in ("style", "align") if edit.get(key)}],
                         call.lists, [])
    if "style" in edit:
        p.style = made.style
    ppr = p.get_or_add_pPr()
    if "align" in edit:
        ppr.jc_val = made.get_or_add_pPr().jc_val
    if "keep_with_next" in edit:
        ppr.keepNext_val = edit["keep_with_next"] or None
    if "page_break_before" in edit:
        ppr.pageBreakBefore_val = edit["page_break_before"] or None
    if "list" in edit and edit["list"] is None:
        _leave_list(call, p)
    elif any(key in edit for key in ("list", "level", "restart")):
        _number(call, p, edit)
    call.changed.append(p)


def _own_number(call: _Call, p):
    try:
        root = call.document.part.part_related_by(RT.NUMBERING).element
    except KeyError:
        root = None
    return Numbering(root, call.document.styles.element).compute([p])[0]


def _leave_list(call: _Call, p) -> None:
    ppr = p.get_or_add_pPr()
    for own in ppr.findall(W_NUM_PR):
        ppr.remove(own)
    if _own_number(call, p).numbered:       # by its style: only the list that is no list takes it out
        ppr.get_or_add_numPr().get_or_add_numId().val = 0


def _number(call: _Call, p, edit: dict) -> None:
    name, level, before = edit.get("list"), edit.get("level"), _before(call, p)
    own = _own_number(call, p)
    if name is None and own.numbered:
        name, level = own.list, own.level if level is None else level
        if "restart" not in edit:
            before = [p]        # it stays in its own w:num: the nearest paragraph of its list is itself
    elif name is None and level is None:
        raise Refused(f"item {edit['n']} is not in a list, so it has no list to restart. Name the list in the "
                      f"key 'list'.")
    call.lists.number(p, name, level, edit.get("restart", False), before)


def _set_cell(call: _Call, edit: dict) -> None:
    n = edit["n"]
    cell = _cell(call.items[n - 1], edit["row"], edit["col"])
    content = [child for child in cell if child.tag != W_TC_PR]
    keeps = None        # with a text, the cell's first paragraph stays and is rewritten
    if "text" in edit:
        keeps = next((block for block in wml.block_children(cell) if block.tag == wml.W_P), None)
    old = _held(call, wml.paragraphs(cell), content, keeps)
    if "text" in edit:
        new = [OxmlElement("w:p") if keeps is None else keeps]
        _rewrite(call, new[0], inline.parse(edit["text"]), content)
    else:
        new = _build_at(call, edit["blocks"], content[0].addprevious if content else cell.append)
        _put_anchors(call, _take_anchors(content), new[0])
    for child in content:
        if child.getparent() is cell:
            cell.remove(child)
    cell.extend(new)
    _lost(call, n, old, _has(wml.paragraphs(cell)), [] if keeps is None else _mark(keeps))
    call.changed.append(call.items[n - 1])


def _set_header(call: _Call, edit: dict) -> None:
    which = edit["op"].removeprefix("set_")
    for entry in headers.set_text(call.document, which, edit["text"], edit.get("pages", "all")):
        _note(call.dropped, entry["part"], entry["what"])


def _replace_text(call: _Call, edit: dict) -> None:
    find, pieces = edit["find"], _literal(edit["with"])
    found = [(p, item, *_search(p, find, in_field)) for p, item, in_field in _searched(call, edit)]
    count, skipped = (sum(len(matches) for _, _, matches, _ in found), sum(skips for *_, skips in found))
    if count != 1 and not edit.get("all", False):
        _refuse_matches(edit, count, skipped)
    for p, item, matches, _ in found:
        if matches:
            marks = [kind for kind in (*_content(call, p), *_mark(p)) if kind in _MARKS]
            for match in matches:
                if call.marker:
                    tracked.replace_runs(isolate(match, call.ids), edit["with"], call.marker)
                else:
                    _write(isolate(match, call.ids), pieces)
            if item is not None:
                call.changed.append(item)
                if item in call.numbers:
                    _note(call.touched, call.numbers[item], marks)
    call.replaced.append({"find": find, "count": count, "skipped": skipped})


def _refuse_matches(edit: dict, count: int, skipped: int) -> None:
    find, where = edit["find"], f"item {edit['n']}" if "n" in edit else "the document"
    if count:
        narrow = "make find longer until it is found once" if "n" in edit else "give n"
        raise Refused(f"the text {find!r} occurs {count} times in {where}; {narrow}, or all: true.")
    beside = ""
    if skipped:
        beside = (f" It occurs {skipped} time{'s' if skipped > 1 else ''} inside a field, link or tracked change, "
                  f"or across something that is not text (a picture, a note, the mark of a comment), where this "
                  f"plugin does not replace; give the whole paragraph a new text with a replace.")
    raise Refused(f"the text {find!r} was not found in {where}.{beside}")


def _literal(text) -> list:
    """The pieces of a text that is taken as it stands: no marks, a tab is a tab."""
    if not isinstance(text, str):
        raise Refused(f"the key 'with' must be a text, not {text!r}.")
    if "\n" in text or "\r" in text:
        raise Refused("the key 'with' holds a newline, and replace_text writes inside one paragraph. Write the "
                      "text of one paragraph; an insert adds a paragraph.")
    return inline.parse(inline.to_text([inline.Piece("text", text)]))


def _searched(call: _Call, edit: dict) -> list:
    """The paragraphs a replace_text looks in, as the document is now, each with the item it belongs to
    (None in a header or footer) and whether it begins inside a field another paragraph opened: now, or in
    the version read, when the call has since rewritten the paragraph that opened it."""
    inside = call.in_field | _in_field(call.body)
    if "n" in edit:
        item = call.items[edit["n"] - 1]
        return [(p, item, p in inside) for p in _paragraphs(item)]
    places = [(p, item, p in inside) for item in reading.item_elements(call.document) for p in _paragraphs(item)]
    if edit.get("headers"):
        parts = dict.fromkeys(rel.target_part for rel in call.document.part.rels.values()
                              if not rel.is_external and rel.reltype in (RT.HEADER, RT.FOOTER))
        for part in parts:
            inside = _in_field(part.element)
            places += [(p, None, p in inside) for p in wml.paragraphs(part.element)]
    return places


def _write(runs: list, pieces: list) -> None:
    """Put the text of ``pieces`` in place of what ``runs`` hold: in the first run, which keeps its
    properties; the others go, and with no text the first goes too."""
    first = runs[0]
    for child in list(first):
        if child.tag != W_RPR:
            first.remove(child)
    for made in inline.new_runs(pieces):
        first.extend(list(made))
    for run in runs[1:] if pieces else runs:
        run.getparent().remove(run)


_STEPS = ({"insert": _insert},
          {"replace": _replace, "set": _set, "set_cell": _set_cell, "replace_text": _replace_text,
           "set_header": _set_header, "set_footer": _set_header})


# ---------------------------------------------------------------- step 4: deletes

def _delete(call: _Call, edits: list) -> None:
    """Remove the items of every delete of the call together, so that an anchor goes straight to an item
    that stays."""
    gone = {call.items[n - 1]: n for edit in edits if edit["op"] == "delete" for n in _named(edit)}
    if not gone:
        return
    if call.marker:
        for p, n in gone.items():
            _note(call.touched, n, [kind for kind in _held(call, [p]) if kind in _MARKS])
            tracked.mark_deleted(p, call.marker)
            call.changed.append(p)
        return
    first = min(gone, key=gone.get)
    if not any(_paragraphs(item) for item in reading.item_elements(call.document) if item not in gone):
        first.addprevious(OxmlElement("w:p"))       # a body needs a paragraph, and the anchors a carrier
    carriers = _carriers(reading.item_elements(call.document), gone)
    for item in sorted(gone, key=gone.get):
        _lost(call, gone[item], _held(call, _paragraphs(item), [item]))
        _put_anchors(call, _take_anchors([item]), carriers[item])
        item.getparent().remove(item)
    call.deleted = len(gone)


def _carriers(now: list, gone: dict) -> dict:
    """For each item that goes, the paragraph its anchors go to: the first paragraph of the next item that
    stays, else the last paragraph of the last item that stays before it."""
    carriers, nearest = {}, None
    for item in reversed(now):
        if item in gone:
            carriers[item] = nearest
        elif _paragraphs(item):
            nearest = _paragraphs(item)[0]
    nearest = None
    for item in now:
        if item not in gone:
            nearest = _paragraphs(item)[-1] if _paragraphs(item) else nearest
        elif carriers[item] is None:
            carriers[item] = nearest
    return carriers


def _refuse_touching_tables(call: _Call) -> None:
    """Two tables that touch are one table to Word: refuse a table of this call that ends up next to one."""
    now = reading.item_elements(call.document)
    for at in range(1, len(now)):
        first, second = now[at - 1], now[at]
        if first.tag == second.tag == wml.W_TBL and (first in call.tables or second in call.tables):
            raise Refused(f"A table would directly follow a table{_place(call, now, at)} and Word would join "
                          f"them; put a paragraph between them, an empty one will do.")


def _place(call: _Call, now: list, at: int) -> str:
    """Where two tables touch (the second is ``now[at]``), by an item of the version read."""
    if now[at - 1] in call.numbers:
        return f" (after item {call.numbers[now[at - 1]]})"
    if now[at] in call.numbers:
        return f" (before item {call.numbers[now[at]]})"
    before = [call.numbers[item] for item in now[:at] if item in call.numbers]
    after = [call.numbers[item] for item in now[at:] if item in call.numbers]
    return f" (after item {before[-1]})" if before else f" (before item {after[0]})" if after else ""


# ---------------------------------------------------------------- finding a text in a paragraph

@dataclass
class _Atom:
    """One character of a paragraph as it is read, and where it stands in the file."""
    text: str
    zone: int | None    # the atoms of one zone can be replaced together; None: text that is not replaced
    run: object
    child: object       # the w:t, w:tab ... that says it
    at: int             # its place in the w:t's text as read


@dataclass(frozen=True, eq=False)
class _Match:
    atoms: list         # every atom of the paragraph; the matches of one search share them
    start: int
    end: int


@dataclass
class _Text:
    """A paragraph being read into atoms."""
    fields: list                # one per complex field that is open: whether its result has begun
    atoms: list = field(default_factory=list)
    zone: int = 0


_BETWEEN = {W_PPR, *_STARTS, *_ENDS, *(qn(f"w:{name}") for name in ("proofErr", "permStart", "permEnd"))}
_DELETED = {qn("w:del"), qn("w:moveFrom"), qn("w14:conflictDel")}
_NOT_CONTENT = {W_RPR, qn("w:lastRenderedPageBreak")}
_AS_SPACE = str.maketrans("\r\n", "  ")


def find_matches(p, find: str, *, in_field: bool = False) -> list:
    """The places in paragraph ``p``, in the "all changes accepted" view, where the literal text ``find``
    occurs, left to right and not overlapping, as matches for ``isolate``. A tab is ``\\t``, a line break
    ``\\n``. A match lies in plain runs that are direct children of the paragraph, or of one ``w:ins`` in
    it: runs that hold nothing but text, tabs, line breaks and no-break hyphens. An occurrence that
    includes or crosses anything else (a field, a link, the edge of a tracked change, a content control,
    a run that holds a picture, a note or a comment reference) is not a match, and neither is one that
    lies in more than one run when one of them carries a tracked change of its look (``w:rPrChange``):
    inside that one run it is a match. ``skipped_matches`` counts those. The paragraph is not changed.

    ``in_field`` says that the paragraph begins inside a field another paragraph opened (see
    ``wml.starting_inside_a_field``), which the paragraph alone cannot tell: its text is then that field's
    and nothing in it is a match, up to where the field ends."""
    return _search(p, find, in_field)[0]


def skipped_matches(p, find: str, *, in_field: bool = False) -> int:
    """How many times ``find`` occurs in ``p`` where it is not a match (see ``find_matches``)."""
    return _search(p, find, in_field)[1]


def isolate(match, ids=None) -> list:
    """Split the runs at the two ends of a match and return the runs (``w:r``) that now hold exactly the
    matched text, in order, still in place. Each piece of a split run keeps the run's properties; a
    tracked change of them (``w:rPrChange``) is kept on every piece, each copy under a new ``w:id``: from
    ``ids`` (``tracked.Ids``, above every id of the package), as every call gives it, or else above every
    id of the paragraph's own part. The other matches of the same search stay good, in whatever order they
    are isolated."""
    _split_before(match.atoms, match.start, ids)
    _split_before(match.atoms, match.end, ids)
    runs = []
    for atom in match.atoms[match.start:match.end]:
        if not runs or runs[-1] is not atom.run:
            runs.append(atom.run)
    return runs


def _search(p, find: str, in_field: bool = False) -> tuple[list, int]:
    atoms = _atoms(p, in_field)
    text = "".join(atom.text for atom in atoms)
    matches, skipped, counted_to = [], 0, 0
    at = text.find(find) if find else -1
    while at >= 0:
        end = at + len(find)
        if _replaceable(atoms[at:end]):
            matches.append(_Match(atoms, at, end))
            at = text.find(find, end)
            continue
        if at >= counted_to:        # occurrences that overlap count once
            skipped, counted_to = skipped + 1, end
        at = text.find(find, at + 1)
    return matches, skipped


def _replaceable(atoms: list) -> bool:
    """Whether the atoms can be replaced together: they are of one zone, and of one run, or of runs none
    of which carries a tracked change of its look, which would go with the run."""
    zones = {atom.zone for atom in atoms}
    if len(zones) != 1 or None in zones:
        return False
    runs = dict.fromkeys(atom.run for atom in atoms)
    return len(runs) == 1 or all(run.find(f"{W_RPR}/{W_RPR_CHANGE}") is None for run in runs)


def _atoms(p, in_field: bool) -> list:
    text = _Text(fields=[True] * max(_fields_begun_before(p), int(in_field)))
    _read(p, text, plain=True, top=True)
    return text.atoms


def _fields_begun_before(p) -> int:
    """How many complex fields are open where the paragraph begins: the ends it has without a begin."""
    depth = lowest = 0
    for fld_char in p.iter(W_FLD_CHAR):
        depth += {"begin": 1, "end": -1}.get(fld_char.get(W_FLD_CHAR_TYPE), 0)
        lowest = min(lowest, depth)
    return -lowest


def _read(container, text: _Text, plain: bool, top: bool) -> None:
    """Read the runs of ``container``. Whatever stands between runs and is not a bare mark begins a new
    zone; what is inside it is read as text that is not replaced, a ``w:ins`` in the paragraph aside."""
    for child in container:
        tag = child.tag
        if not isinstance(tag, str) or tag in _BETWEEN:
            continue
        if tag == W_R:
            _read_run(child, text, plain)
            continue
        text.zone += 1
        if tag not in _DELETED:
            _read(child, text, plain and top and tag == W_INS, top=False)
            text.zone += 1


def _read_run(r, text: _Text, plain: bool) -> None:
    content = [child for child in r if isinstance(child.tag, str) and child.tag not in _NOT_CONTENT]
    plain = plain and not text.fields and all(_said(child) is not None for child in content)
    zone = text.zone if plain else None
    for child in content:
        if child.tag == W_FLD_CHAR:
            _field_char(child.get(W_FLD_CHAR_TYPE), text.fields)
        elif all(text.fields):      # not in the instruction of a field
            text.atoms.extend(_Atom(ch, zone, r, child, at) for at, ch in enumerate(_said(child) or ""))
    if not plain:
        text.zone += 1      # nothing matches across it, even when it says no text


def _field_char(kind: str | None, fields: list) -> None:
    if kind == "begin":
        fields.append(False)
    elif kind == "separate" and fields:
        fields[-1] = True
    elif kind == "end" and fields:
        fields.pop()


def _said(child) -> str | None:
    """What a child of a run says as text, as ``inline.read`` reads it; None when it is no text."""
    tag = child.tag
    if tag == W_T:
        return _shown(child).translate(_AS_SPACE)
    if tag == W_TAB:
        return "\t"
    if tag == W_CR or (tag == W_BR and child.get(W_TYPE) not in ("page", "column")):
        return "\n"
    return "\u2011" if tag == W_NO_BREAK_HYPHEN else None


def _shown(t) -> str:
    """The text of a ``w:t`` as Word shows it: without ``xml:space="preserve"`` the outer white space is
    dropped and a tab inside is a space. An XML comment inside it says nothing and does not cut it."""
    text = "".join(t.itertext())
    return text if t.get(XML_SPACE) == "preserve" else text.strip(" \t\r\n").replace("\t", " ")


def _split_before(atoms: list, k: int, ids) -> None:
    """Cut a run in two where atom k begins, unless the run begins or ends there: what the run says from
    atom k on moves to a new run after it, and the atoms follow."""
    if not 0 < k < len(atoms) or atoms[k - 1].run is not atoms[k].run:
        return
    run, child, at = atoms[k].run, atoms[k].child, atoms[k].at
    for t in run.findall(W_T):      # each piece shows the white space at its new edges
        shown = _shown(t)
        t.clear()       # also an XML comment inside it, which a cut could not place
        t.set(XML_SPACE, "preserve")
        t.text = shown
    rest = OxmlElement("w:r")
    rest.attrib.update(run.attrib)
    rpr = run.find(W_RPR)
    if rpr is not None:
        rest.append(copy.deepcopy(rpr))
    moving = [child, *child.itersiblings()]
    if at:
        moving[0] = cut = OxmlElement("w:t")
        cut.set(XML_SPACE, "preserve")
        child.text, cut.text = child.text[:at], child.text[at:]
    rest.extend(moving)
    run.addnext(rest)
    for change in rest.iter(W_RPR_CHANGE):
        change.set(W_ID, ids.next_id() if ids else str(wml.max_id(run.getroottree().getroot()) + 1))
    for atom in atoms[k:]:
        if atom.run is not run:
            break
        if at and atom.child is child:
            atom.child, atom.at = cut, atom.at - at
        atom.run = rest
