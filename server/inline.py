"""Inline marks: a paragraph's content as text with marks, and back.

The agent reads a paragraph as one text (``Page <b><page/></b> of <pages/>``) and writes such a text back.
Between the text and the file stands a list of pieces: text with four on/off marks (bold, italic, single
underline, yellow highlight), line breaks, tabs, page and page-count fields.

Guarantees:

- ``parse`` and ``to_text`` are exact inverses: ``parse(to_text(pieces)) == normalised(pieces)`` for every
  list of pieces, so literal text never turns into a mark and a mark never into literal text.
- ``read`` of a paragraph made of ``new_runs(pieces)`` gives the pieces back.
- ``read`` gives the "all changes accepted" view. It recognises the shapes ``new_runs`` writes and names
  in ``has`` everything else the paragraph holds. So when ``has`` is empty, writing the text read back with
  ``new_runs(pieces, base_properties(p))`` gives the same runs again (run boundaries aside), and when it
  is not, ``has`` says what kind of thing a rewrite would lose.

Nothing here changes the paragraph it is given.
"""
from __future__ import annotations

import copy
from dataclasses import dataclass, field, replace
from itertools import groupby

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from refusal import Refused
from wml import W_SDT, W_SDT_CONTENT, W_VAL, on_off


@dataclass(frozen=True)
class Piece:
    kind: str            # "text", "br", "tab", "page", "pages"
    text: str = ""       # for kind "text" only, never empty there
    b: bool = False
    i: bool = False
    u: bool = False
    mark: bool = False   # the four marks apply to every kind (a tab or a field can be bold)


_MARKS = ("b", "i", "u", "mark")    # the order marks are opened in, outermost first
_OPENING = {f"<{m}>": m for m in _MARKS}
_CLOSING = {f"</{m}>": m for m in _MARKS}
_ALONE = {"<br/>": "br", "<page/>": "page", "<pages/>": "pages"}
_TAGS = (*_OPENING, *_CLOSING, *_ALONE)
_ENTITIES = {"&lt;": "<", "&gt;": ">", "&amp;": "&"}
_WRITTEN = {"br": "<br/>", "tab": "\t", "page": "<page/>", "pages": "<pages/>"}
_NO_MARKS = (False, False, False, False)


def _marks(piece: Piece) -> tuple[bool, bool, bool, bool]:
    return (piece.b, piece.i, piece.u, piece.mark)


def _starts(text: str, at: int, words) -> str | None:
    """The one of ``words`` that ``text`` reads at position ``at``, if any (none is the start of another)."""
    for word in words:
        if text.startswith(word, at):
            return word
    return None


def normalised(pieces: list[Piece]) -> list[Piece]:
    """The same content with adjacent text pieces of equal marks joined (and no empty text piece)."""
    out: list[Piece] = []
    filled = [p for p in pieces if p.kind != "text" or p.text]
    for (kind, _), group in groupby(filled, key=lambda p: (p.kind, _marks(p))):
        same = list(group)
        if kind == "text":
            out.append(replace(same[0], text="".join(p.text for p in same)))
        else:
            out.extend(replace(p, text="") for p in same)
    return out


# ---------------------------------------------------------------- text with marks -> pieces

def parse(text: str) -> list[Piece]:
    """The pieces a text with marks says, read in one pass from the left: at each position an entity, else
    one of the exact tags, else one literal character. Refuses, with the 1-based character position, a
    newline, a character a Word file cannot hold, an unclosed mark, a closing mark never opened, crossed
    marks and a mark opened twice."""
    pieces: list[Piece] = []
    opened: dict[str, int] = {}     # mark -> where it was opened; the last one is the innermost
    marks: dict[str, bool] = {}
    at = 0
    while at < len(text):
        ch, here = text[at], at + 1
        word = _starts(text, at, _ENTITIES) if ch == "&" else _starts(text, at, _TAGS) if ch == "<" else None
        if word is None:
            _check_character(ch, here)
            pieces.append(Piece("tab", **marks) if ch == "\t" else Piece("text", ch, **marks))
        elif word in _ENTITIES:
            pieces.append(Piece("text", _ENTITIES[word], **marks))
        elif word in _ALONE:
            pieces.append(Piece(_ALONE[word], **marks))
        else:
            if word in _OPENING:
                _open(opened, _OPENING[word], here)
            else:
                _close(opened, _CLOSING[word], here)
            marks = dict.fromkeys(opened, True)
        at += len(word) if word else 1
    if opened:
        left = " and ".join(f"<{m}> opened at character {where}" for m, where in opened.items())
        raise Refused(f"The text never closes {left}. Close every mark it opens; write &lt; for a "
                      f"literal < that would otherwise read as a mark.")
    return normalised(pieces)


def _check_character(ch: str, here: int) -> None:
    if ch in "\n\r":
        raise Refused(f"The text has a newline at character {here}. One paragraph per block; use <br/> "
                      f"for a line break inside a paragraph.")
    code = ord(ch)
    if (code < 0x20 and ch != "\t") or 0xD800 <= code <= 0xDFFF or code in (0xFFFE, 0xFFFF):
        raise Refused(f"The text has a control character (U+{code:04X}) at character {here} that a Word "
                      f"file cannot hold. Leave it out.")


def _open(opened: dict[str, int], mark: str, here: int) -> None:
    if mark in opened:
        raise Refused(f"<{mark}> at character {here} opens a mark that is already open since character "
                      f"{opened[mark]}. Close it with </{mark}> before opening it again.")
    opened[mark] = here


def _close(opened: dict[str, int], mark: str, here: int) -> None:
    if mark not in opened:
        raise Refused(f"</{mark}> at character {here} closes a mark that is not open. Remove it, or write "
                      f"&lt;/{mark}> if those characters are meant as text.")
    innermost = next(reversed(opened))
    if innermost != mark:
        raise Refused(f"</{mark}> at character {here} crosses <{innermost}>, which is still open. Marks "
                      f"nest: close <{innermost}> first.")
    del opened[mark]


# ---------------------------------------------------------------- pieces -> text with marks

def to_text(pieces: list[Piece]) -> str:
    """The text with marks that says ``pieces``: the exact inverse of ``parse``. Marks are opened in the
    order b, i, u, mark; a character is written as an entity only where it would otherwise read as an
    entity or a tag."""
    out: list[str] = []
    on = _NO_MARKS
    for piece in normalised(pieces):
        out.append(_switch(on, _marks(piece)))
        on = _marks(piece)
        out.append(_escaped(piece.text) if piece.kind == "text" else _WRITTEN[piece.kind])
    out.append(_switch(on, _NO_MARKS))
    return "".join(out)


def _switch(on: tuple, wanted: tuple) -> str:
    """The tags that take the open marks from ``on`` to ``wanted``: from the outermost mark that differs
    inwards, what is open is closed (innermost first) and what is wanted is opened."""
    if on == wanted:
        return ""
    first = next(k for k in range(len(_MARKS)) if on[k] != wanted[k])
    inner = range(first, len(_MARKS))
    return ("".join(f"</{_MARKS[k]}>" for k in reversed(inner) if on[k])
            + "".join(f"<{_MARKS[k]}>" for k in inner if wanted[k]))


def _escaped(text: str) -> str:
    # A piece's text is followed by a tag, a tab or the end, never by more text, so what reads as an
    # entity or a tag can be decided inside the piece.
    out: list[str] = []
    for at, ch in enumerate(text):
        if ch == "&" and _starts(text, at, _ENTITIES):
            out.append("&amp;")
        elif ch == "<" and _starts(text, at, _TAGS):
            out.append("&lt;")
        else:
            out.append(ch)
    return "".join(out)


def plain(pieces: list[Piece]) -> str:
    """The text without marks: a line break as a newline, a tab as a tab, a field as nothing."""
    said = {"br": "\n", "tab": "\t"}
    return "".join(p.text if p.kind == "text" else said.get(p.kind, "") for p in pieces)


# ---------------------------------------------------------------- paragraph -> pieces and `has`

W_R, W_RPR, W_PPR, W_T = qn("w:r"), qn("w:rPr"), qn("w:pPr"), qn("w:t")
W_B, W_B_CS, W_I, W_I_CS = qn("w:b"), qn("w:bCs"), qn("w:i"), qn("w:iCs")
W_U, W_HIGHLIGHT = qn("w:u"), qn("w:highlight")
W_RPR_CHANGE = qn("w:rPrChange")
W_TAB, W_PTAB, W_BR, W_CR = qn("w:tab"), qn("w:ptab"), qn("w:br"), qn("w:cr")
W_NO_BREAK_HYPHEN, W_SYM = qn("w:noBreakHyphen"), qn("w:sym")
W_FLD_CHAR, W_FLD_CHAR_TYPE, W_INSTR_TEXT = qn("w:fldChar"), qn("w:fldCharType"), qn("w:instrText")
W_FLD_SIMPLE, W_INSTR, W_FLD_DATA = qn("w:fldSimple"), qn("w:instr"), qn("w:fldData")
W_HYPERLINK, W_COMMENT_REFERENCE, W_TYPE = qn("w:hyperlink"), qn("w:commentReference"), qn("w:type")
XML_SPACE = qn("xml:space")

HAS_ORDER = _HAS = ("link", "field", "image", "comment", "change", "footnote", "page_break", "formatting", "other")
_INSERTED = {qn("w:ins"), qn("w:moveTo"), qn("w14:conflictIns")}
_DELETED = {qn("w:del"), qn("w:moveFrom"), qn("w14:conflictDel")}
_MOVE_RANGE = {qn("w:moveFromRangeStart"), qn("w:moveFromRangeEnd"), qn("w:moveToRangeStart"),
               qn("w:moveToRangeEnd")}
_LOOKED_THROUGH = {qn("w:smartTag"), qn("w:customXml"), qn("w:bdo"), qn("w:dir")}
_COMMENT_RANGE = {qn("w:commentRangeStart"), qn("w:commentRangeEnd")}
_PICTURE = (qn("w:drawing"), qn("w:pict"), qn("w:object"))
_NOTE_REFERENCE = {qn("w:footnoteReference"), qn("w:endnoteReference")}
# what carries nothing a rewrite could lose; the properties of a wrapper go with the wrapper, which is announced
_NOTHING = {W_PPR, qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:proofErr"), qn("w:permStart"),
            qn("w:permEnd"), qn("w:smartTagPr"), qn("w:customXmlPr"), W_FLD_DATA}
_NOTHING_IN_RUN = {W_RPR, qn("w:lastRenderedPageBreak")}
# what two runs may differ in and still count as looking the same once the four marks are written back
_NOT_COMPARED = {W_B, W_B_CS, W_I, W_I_CS, W_U, W_HIGHLIGHT, qn("w:rtl"), qn("w:lang"), qn("w:noProof"),
                 W_RPR_CHANGE}
_PAGE_FIELDS = {"PAGE": "page", "NUMPAGES": "pages"}
_XML_SPACES = " \t\r\n"
_NO_LOOK = (_NO_MARKS, (), False)


@dataclass(eq=False)
class _Field:
    """A field that has begun and not yet ended."""
    start: int                  # how many pieces had been read when it began
    looks: list                 # the look of every run from its begin on
    code: list[str] = field(default_factory=list)
    in_result: bool = False     # past its `separate`: what follows is shown, not instruction
    plain: bool = True          # nothing but what the writer writes: no attribute more, no field inside


@dataclass
class _Reading:
    read: list = field(default_factory=list)        # (piece, the run's other properties, odd) per piece
    has: set[str] = field(default_factory=set)
    fields: list[_Field] = field(default_factory=list)


def read(p) -> tuple[list[Piece], list[str]]:
    """The pieces of a paragraph (``w:p``) in the accepted view, normalised, and its ``has`` list: the
    kinds of thing it holds that the pieces do not say, in the order ``link``, ``field``, ``image``,
    ``comment``, ``change``, ``footnote``, ``page_break``, ``formatting``, ``other``. The paragraph mark
    is not looked at."""
    reading = _Reading()
    _walk(p, reading)
    if reading.fields:
        reading.has.add("field")
    if _looks_differ(p, reading):
        reading.has.add("formatting")
    return normalised([piece for piece, _, _ in reading.read]), [name for name in _HAS if name in reading.has]


def _looks_differ(p, reading: _Reading) -> bool:
    """Whether a rewrite would change how something read looks: a run sets one of the four marks in a
    shape that is not the writer's, or the runs read do not all have the other properties the new runs
    would get, which are those of the paragraph's first run (``base_properties``)."""
    if not reading.read:
        return False
    first = _first_run(p)
    others = {others for _, others, _ in reading.read}
    if first is not None:
        others.add(_look(first)[1])
    return len(others) > 1 or any(odd for _, _, odd in reading.read)


def _elements(parent) -> list:
    """The child elements: comments and processing instructions, which say nothing, are passed over."""
    return [child for child in parent if isinstance(child.tag, str)]


def _said(el) -> str:
    """The text of a ``w:t`` or ``w:instrText``, whole also when a comment stands in it."""
    return "".join(el.itertext())


def _walk(container, reading: _Reading) -> None:
    for child in _elements(container):
        tag = child.tag
        if tag in _NOTHING:
            continue
        if tag == W_R:
            _run(child, reading)
        elif tag in _INSERTED:
            reading.has.add("change")
            _walk(child, reading)
        elif tag in _DELETED or tag in _MOVE_RANGE:
            reading.has.add("change")
        elif tag == W_HYPERLINK:
            reading.has.add("link")
            _walk(child, reading)
        elif tag == W_FLD_SIMPLE:
            _simple_field(child, reading)
        elif tag in _LOOKED_THROUGH:
            reading.has.add("other")
            _walk(child, reading)
        elif tag == W_SDT:
            reading.has.add("other")
            content = child.find(W_SDT_CONTENT)
            if content is not None:
                _walk(content, reading)
        elif tag in _COMMENT_RANGE:
            reading.has.add("comment")
        else:
            _unknown(child, reading)


def _run(r, reading: _Reading) -> None:
    look = _look(r)
    rpr = r.find(W_RPR)
    if rpr is not None and rpr.find(W_RPR_CHANGE) is not None:
        reading.has.add("change")
    for open_field in reading.fields:
        open_field.looks.append(look)
    for child in _elements(r):
        tag = child.tag
        if tag in _NOTHING_IN_RUN:
            continue
        if tag == W_T:
            _text(child, look, reading)
        elif tag == W_TAB:
            _say(reading, "tab", look)
        elif tag == W_BR and child.get(W_TYPE) in ("page", "column"):
            reading.has.add("page_break")
        elif tag == W_BR:
            _say(reading, "br", look)
            if set(child.attrib) - {W_TYPE}:
                reading.has.add("other")    # a break that clears floating objects
        elif tag in _PICTURE:
            reading.has.add("image")
        elif tag in _NOTE_REFERENCE:
            reading.has.add("footnote")
        elif tag == W_COMMENT_REFERENCE:
            reading.has.add("comment")
        elif tag == W_FLD_CHAR:
            _field_char(child, look, reading)
        elif tag == W_INSTR_TEXT and reading.fields and not reading.fields[-1].in_result:
            reading.fields[-1].code.append(_said(child))
        else:
            _unknown(child, reading)
            if tag == W_CR:
                _say(reading, "br", look)
            elif tag == W_PTAB:
                _say(reading, "tab", look)
            elif tag == W_NO_BREAK_HYPHEN:
                _say(reading, "text", look, "\u2011")
            elif tag == W_SYM:
                _say(reading, "text", look, "\ufffd")


def _unknown(el, reading: _Reading) -> None:
    """Something the writer never writes and that has no kind of its own: a rewrite would lose it."""
    holds_picture = next(el.iter(*_PICTURE), None) is not None
    reading.has.add("image" if holds_picture else "other")


def _look(r) -> tuple:
    """A run's four marks, its other properties as what they say, and whether it sets bold, italic,
    underline or highlight in a shape that is not the writer's (off, another underline or highlight, an
    attribute more, a complex-script twin that does not follow)."""
    rpr = r.find(W_RPR)
    if rpr is None:
        return _NO_LOOK
    b, b_cs, i, i_cs, u, highlight = (rpr.find(tag) for tag in (W_B, W_B_CS, W_I, W_I_CS, W_U, W_HIGHLIGHT))
    marks = (_is_on(b), _is_on(i), _is_exactly(u, "single"), _is_exactly(highlight, "yellow"))
    twins = ((b_cs, marks[0]), (i_cs, marks[1]))
    odd = (any(el is not None and not on for el, on in zip((b, i, u, highlight), marks))
           or any(twin is not None and not (on and _is_on(twin)) for twin, on in twins))
    others = tuple(_shape(child) for child in _elements(rpr) if child.tag not in _NOT_COMPARED)
    return marks, others, odd


def _shape(el) -> tuple:
    """An element as what it says (name, attributes, text, child elements), however it is written."""
    return (el.tag, tuple(sorted(el.attrib.items())), (el.text or "").strip(),
            tuple(_shape(child) for child in _elements(el)))


def _is_on(el) -> bool:
    return el is not None and on_off(el) and not set(el.attrib) - {W_VAL}


def _is_exactly(el, val: str) -> bool:
    return el is not None and dict(el.attrib) == {W_VAL: val}


def _say(reading: _Reading, kind: str, look: tuple, text: str = "") -> None:
    """Add a piece, unless it stands in the instruction of a field."""
    if all(open_field.in_result for open_field in reading.fields):
        marks, others, odd = look
        reading.read.append((Piece(kind, text, *marks), others, odd))


def _text(t, look: tuple, reading: _Reading) -> None:
    # As Word shows it: without xml:space="preserve" the outer white space is dropped and a tab inside is
    # a space; a newline is a space either way.
    text = _said(t)
    if t.get(XML_SPACE) != "preserve":
        text = text.strip(_XML_SPACES).replace("\t", " ")
    if any(ch in text for ch in "\t\r\n"):
        reading.has.add("other")            # the writer says a tab with w:tab, never inside w:t
    for n, part in enumerate(text.replace("\r", " ").replace("\n", " ").split("\t")):
        if n:
            _say(reading, "tab", look)
        if part:
            _say(reading, "text", look, part)


def _field_char(fld_char, look: tuple, reading: _Reading) -> None:
    kind = fld_char.get(W_FLD_CHAR_TYPE)
    as_written = not _elements(fld_char) and not set(fld_char.attrib) - {W_FLD_CHAR_TYPE}   # not locked, no data
    if kind == "begin":
        _holds_a_field(reading)
        reading.fields.append(_Field(start=len(reading.read), looks=[look], plain=as_written))
    elif not reading.fields:
        reading.has.add("field")    # the rest of a field that began in an earlier paragraph
    else:
        reading.fields[-1].plain &= as_written
        if kind == "separate":
            reading.fields[-1].in_result = True
        elif kind == "end":
            _end_field(reading.fields.pop(), reading)


def _simple_field(fld, reading: _Reading) -> None:
    """Read like a complex field in its result, so that both kinds are judged and announced alike."""
    _holds_a_field(reading)
    as_written = not set(fld.attrib) - {W_INSTR} and fld.find(W_FLD_DATA) is None
    inside = _Field(start=len(reading.read), looks=[], code=[fld.get(W_INSTR) or ""], in_result=True,
                    plain=as_written)
    depth = len(reading.fields)
    reading.fields.append(inside)
    _walk(fld, reading)
    if reading.fields[depth:] == [inside]:
        _end_field(reading.fields.pop(), reading)
    else:   # a complex field begins or ends inside it and not with it
        del reading.fields[depth:]
        reading.has.add("field")


def _holds_a_field(reading: _Reading) -> None:
    for open_field in reading.fields:
        open_field.plain = False


def _end_field(ended: _Field, reading: _Reading) -> None:
    """A complete field: one page or page-count piece when it is one in the writer's shape (its cached
    result is then not text), else another field, whose result has been read as text."""
    page_kind = _page_kind("".join(ended.code)) if ended.plain else None
    if page_kind is None:
        reading.has.add("field")
        return
    del reading.read[ended.start:]
    # The marks of its first run; odd when its runs do not all look the same, because it is written back
    # as runs that do.
    marks, others, _ = ended.looks[0] if ended.looks else _NO_LOOK
    uneven = any(look != (marks, others, False) for look in ended.looks)
    _say(reading, page_kind, (marks, others, uneven))


def _page_kind(code: str) -> str | None:
    """``page`` or ``pages`` when a field instruction is exactly PAGE or NUMPAGES, alone or with the one
    switch ``\\* MERGEFORMAT``; any other switch changes what the field prints."""
    words = code.upper().split()
    if not words or "".join(words[1:]) not in ("", "\\*MERGEFORMAT"):
        return None
    return _PAGE_FIELDS.get(words[0])


# ---------------------------------------------------------------- pieces -> runs

# CT_RPr's children in schema order (ECMA-376 Part 1, EG_RPrBase)
_RPR_ORDER = tuple(qn(f"w:{name}") for name in (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
    "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
    "em", "lang", "eastAsianLayout", "specVanish", "oMath"))
_MARK_ELEMENTS = (("w:b", None), ("w:i", None), ("w:u", "single"), ("w:highlight", "yellow"))
_INSTRUCTION = {"page": " PAGE ", "pages": " NUMPAGES "}
_NOT_KEPT = {W_B, W_B_CS, W_I, W_I_CS, W_U, W_HIGHLIGHT, W_RPR_CHANGE}


def new_runs(pieces: list[Piece], base_rpr=None) -> list:
    """The runs (``w:r``) that say ``pieces``: one per text piece, line break and tab, five for a field
    (a complex field with the cached result ``1``). Each has a copy of ``base_rpr`` plus the elements of
    the marks that are on, in schema order."""
    runs: list = []
    for piece in pieces:
        if piece.kind == "text":
            if piece.text:
                runs.append(_new_run(piece, base_rpr, _text_element("w:t", piece.text)))
        elif piece.kind in ("br", "tab"):
            runs.append(_new_run(piece, base_rpr, OxmlElement(f"w:{piece.kind}")))
        elif piece.kind in _INSTRUCTION:
            content = (_fld_char("begin"), _text_element("w:instrText", _INSTRUCTION[piece.kind]),
                       _fld_char("separate"), _text_element("w:t", "1"), _fld_char("end"))
            runs.extend(_new_run(piece, base_rpr, el) for el in content)
        else:
            raise ValueError(f"unknown kind of piece: {piece.kind!r}")
    return runs


def _new_run(piece: Piece, base_rpr, content):
    r = OxmlElement("w:r")
    rpr = _properties(piece, base_rpr)
    if rpr is not None:
        r.append(rpr)
    r.append(content)
    return r


def _properties(piece: Piece, base_rpr):
    rpr = OxmlElement("w:rPr") if base_rpr is None else copy.deepcopy(base_rpr)
    rpr.tail = None
    for on, (name, val) in zip(_marks(piece), _MARK_ELEMENTS):
        if on:
            for old in rpr.findall(qn(name)):
                rpr.remove(old)
            _insert_in_order(rpr, OxmlElement(name, attrs={W_VAL: val} if val else None))
    return rpr if _elements(rpr) else None


def _insert_in_order(rpr, el) -> None:
    before = _RPR_ORDER[:_RPR_ORDER.index(el.tag) + 1]
    for child in _elements(rpr):
        if child.tag not in before:     # later in the schema, or an extension, which comes after all
            child.addprevious(el)
            return
    rpr.append(el)


def _text_element(name: str, text: str):
    el = OxmlElement(name)
    el.text = text
    if text != text.strip(" "):
        el.set(XML_SPACE, "preserve")
    return el


def _fld_char(kind: str):
    return OxmlElement("w:fldChar", attrs={W_FLD_CHAR_TYPE: kind})


def base_properties(p):
    """The run properties a rewrite of the paragraph's text gives its new runs: a copy of those of its
    first run that is not deleted, without the four marks and without a tracked change of properties;
    None when there is no such run or nothing is left."""
    r = _first_run(p)
    rpr = None if r is None else r.find(W_RPR)
    if rpr is None:
        return None
    base = copy.deepcopy(rpr)
    base.tail = None
    for child in list(base):
        if not isinstance(child.tag, str) or child.tag in _NOT_KEPT:
            base.remove(child)
    return base if len(base) else None


def _first_run(container):
    for child in _elements(container):
        if child.tag == W_R:
            return child
        if child.tag not in _DELETED and child.tag != W_PPR:
            found = _first_run(child)
            if found is not None:
                return found
    return None
