"""Blocks to Word XML: the empty document they go into, the lists of one call, and the new paragraphs
and tables themselves.

Guarantees:

- ``check_blocks`` finds every mistake that can be seen in the blocks and the document's styles, and names
  the block and the field; ``make`` runs it before it creates anything.
- What ``make`` returns is detached: the document's body changes only when the caller places the elements
  (``append``, or the edit module). Only the numbering part grows on the way, by the lists and list
  instances the new paragraphs use.
- Children are written in the order the schema asks for, which python-docx does not check and Word does.

Nothing here saves or stores a file.
"""
from __future__ import annotations

import copy
import io
import math
import re
from contextlib import contextmanager
from datetime import datetime, timezone

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.parts.numbering import NumberingPart
from docx.shared import Mm, Twips
from docx.text.paragraph import Paragraph
from lxml import etree

import default_base
import inline
import wml
from numbering import PRESETS, Numbering, add_definition, num_for
from refusal import Refused

TWIPS_PER_MM = 56.6929
W_SECT_PR = qn("w:sectPr")
_REFERENCES = (qn("w:headerReference"), qn("w:footerReference"))

_R_NAMESPACE = qn("r:id").removesuffix("id")
_ANNOTATIONS = (
    RT.COMMENTS, RT.FOOTNOTES, RT.ENDNOTES,
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
    "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
    "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
    "http://schemas.microsoft.com/office/2011/relationships/people",       # the names of who commented
)
_SEPARATORS = ("separator", "continuationSeparator", "continuationNotice")
_PAGE_SIZES = {"A4": (11906, 16838), "Letter": (12240, 15840)}     # twips, portrait
_ORIENTATIONS = {"portrait": WD_ORIENT.PORTRAIT, "landscape": WD_ORIENT.LANDSCAPE}
_SIDES = ("top", "bottom", "left", "right")
_LEAST_TEXT_MM = 10
_WORD_MAX_MM = 558          # 22 inches, the widest page and table Word takes
_WORD_MAX_COLUMNS = 63
_SHOWN_MOST = 120
_FALLBACK_TEXT_WIDTH = 9360     # twips: Letter with one-inch margins, for a file that sets no page

_ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
          "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
_FIELDS = {
    "paragraph": ("text", "style", "list", "level", "restart", "align", "keep_with_next", "page_break_before"),
    "table": ("rows", "borders", "widths_mm", "keep_together", "style"),
    "page_break": (),
}
_BORDERS = ("top", "left", "bottom", "right", "insideH", "insideV")


@contextmanager
def _at(where: str):
    """Put where it happened in front of a refusal."""
    try:
        yield
    except Refused as exc:
        raise Refused(f"{where}: {exc.reason}") from None


def _names(names) -> str:
    return ", ".join(names) or "none"


def _is_number(value) -> bool:
    """Whether it is a finite number. An integer may still be too large to become a float, so its range is
    checked before anything is computed with it."""
    if isinstance(value, float):
        return math.isfinite(value)
    return isinstance(value, int) and not isinstance(value, bool)


def _shown(value) -> str:
    """What the caller gave, for a refusal: cut when long."""
    try:
        text = repr(value)
    except ValueError:      # Python does not write out an integer of thousands of digits
        return "a value with a number far too large"
    return text if len(text) <= _SHOWN_MOST else text[:_SHOWN_MOST] + "…"


def _refuse_unknown(given, known, what: str) -> None:
    for key in given:
        if key not in known:
            raise Refused(f"{what} {_shown(key)} is not known. Known here: {_names(known)}.")


# ---------------------------------------------------------------- the empty document

def new_document(base: bytes | None = None, page: dict | None = None):
    """A python-docx document with an empty body, ready for blocks: the base file's look and last section
    when ``base`` is given, without its comments and notes, else the default base with ``page`` applied."""
    if base is None:
        document = docx.Document(io.BytesIO(default_base.build()))
        if page is not None:
            with _at("page"):
                _set_page(document.sections[0], page)
        return document
    if page is not None:
        raise Refused("page: the base file sets the page. Leave page out, or build without a base file.")
    document = docx.Document(io.BytesIO(base))
    body = document.element.body
    last = _final_section(body)
    if last is not None:
        _keep_inherited(body, last)
    with _dropping_links(document.part, document.element):
        for child in list(body):
            if child is not last:
                body.remove(child)
    _drop_annotations(document.part)
    _forget_properties(document)
    drop_unused_links(document)
    return document


def drop_unused_links(document) -> int:
    """Remove the links and pictures nothing in the document uses any more, and return how many went: an
    edit takes away the text that used one and leaves its address, or its file, behind. Looks at the main
    part and the parsed parts it relates to (headers, footers, comments, ...); touches no other kind of
    relationship. A picture no relationship reaches is not saved."""
    main = document.part
    parts = {id(part): part for part in
             (main, *(rel.target_part for rel in main.rels.values() if not rel.is_external))
             if isinstance(part, XmlPart)}
    return sum(_drop_unused(part, part.element) for part in parts.values())


_RELATIONSHIPS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_VML_RELID = "{urn:schemas-microsoft-com:office:office}relid"


def _drop_unused(part, root) -> int:
    """Remove the part's links and pictures that nothing in ``root`` refers to. A reference is an attribute
    of the relationships namespace (``r:id``, ``r:embed``, ``r:link``, ``r:pict``, ...) or VML's ``o:relid``;
    a style or bookmark that happens to be called ``rId1`` is not one."""
    links = {rel_id for rel_id, rel in part.rels.items() if rel.reltype in (RT.HYPERLINK, RT.IMAGE)}
    if links:
        links.difference_update(
            value for el in root.iter("*") for name, value in el.attrib.items()
            if name.startswith(_RELATIONSHIPS) or name == _VML_RELID)
    for rel_id in links:
        del part.rels[rel_id]
    return len(links)


def _forget_properties(document) -> None:
    """The base's title, subject, keywords, description, category and the names of who wrote it describe the
    earlier document, not the new one."""
    properties = document.core_properties
    for name in ("title", "subject", "keywords", "comments", "category", "author", "last_modified_by"):
        if getattr(properties, name):
            setattr(properties, name, "")
    properties.revision = 1
    properties.created = properties.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    package = document.part.package
    for rel_id in [rel_id for rel_id, rel in package.rels.items() if rel.reltype == RT.THUMBNAIL]:
        del package.rels[rel_id]        # a preview picture of the earlier document's first page


def _drop_annotations(main) -> None:
    """Empty the parts that hold what was said about the old text: its comments, footnotes and endnotes.
    The parts stay, and so do the separators Word needs among the notes."""
    for rel in main.rels.values():
        if rel.is_external or rel.reltype not in _ANNOTATIONS:
            continue
        part = rel.target_part
        # python-docx parses some of these parts and holds the others as bytes
        parsed = isinstance(part, XmlPart)
        root = part.element if parsed else etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False))
        with _dropping_links(part, root):
            for child in list(root):
                if child.get(qn("w:type")) not in _SEPARATORS:
                    root.remove(child)
        if not parsed:
            _drop_unused(part, root)
            part._blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


@contextmanager
def _dropping_links(part, root):
    """Drop the relationships of every kind (charts and embedded files too, which ``drop_unused_links``
    leaves alone) that only what is removed meanwhile from ``root`` used. Headers and footers stay."""
    before = _links(root)
    yield
    for rel_id in before - _links(root):
        if rel_id in part.rels and part.rels[rel_id].reltype not in (RT.HEADER, RT.FOOTER):
            del part.rels[rel_id]


def _links(root) -> set[str]:
    return {value for el in root.iter() for name, value in el.attrib.items() if name.startswith(_R_NAMESPACE)}


def _final_section(body):
    return next(iter(reversed(body.findall(W_SECT_PR))), None)


def _keep_inherited(body, last) -> None:
    """Give the final section the headers and footers it shows because an earlier section has them: for
    each kind it has none of, the reference of the nearest earlier section."""
    def kind(reference):
        return reference.tag, reference.get(qn("w:type"), "default")

    own = [child for child in last if child.tag in _REFERENCES]
    known = {kind(reference) for reference in own}
    place = len(own)        # the references come first in a section's properties
    for section in reversed(body.findall(f'.//{qn("w:pPr")}/{W_SECT_PR}')):
        for reference in section:
            if reference.tag in _REFERENCES and kind(reference) not in known:
                known.add(kind(reference))
                last.insert(place, copy.deepcopy(reference))
                place += 1


def _set_page(section, page: dict) -> None:
    if not isinstance(page, dict):
        raise Refused(f"must be an object with any of size, orientation, margins_mm, not {_shown(page)}.")
    _refuse_unknown(page, ("size", "orientation", "margins_mm"), "field")
    width, height = section.page_width, section.page_height
    if "size" in page:
        width, height = (Twips(side) for side in _choice(page, "size", _PAGE_SIZES))
    if "orientation" in page:
        section.orientation = _choice(page, "orientation", _ORIENTATIONS)
        if page["orientation"] == "landscape":
            width, height = height, width
    section.page_width, section.page_height = width, height
    margins = page.get("margins_mm", {})
    if not isinstance(margins, dict):
        raise Refused(f'field "margins_mm" must be an object with any of {_names(_SIDES)}, not {_shown(margins)}.')
    with _at('field "margins_mm"'):
        _refuse_unknown(margins, _SIDES, "side")
        for side, value in margins.items():
            if not _is_number(value) or not 0 <= value <= _WORD_MAX_MM:
                raise Refused(f"{side} must be a number of millimetres from 0 to {_WORD_MAX_MM}, not {_shown(value)}.")
            setattr(section, f"{side}_margin", Mm(value))
        for size, one, other in ((width, "left", "right"), (height, "top", "bottom")):
            room = size - getattr(section, f"{one}_margin") - getattr(section, f"{other}_margin")
            if room < Mm(_LEAST_TEXT_MM):
                raise Refused(f"{one} and {other} together leave less than {_LEAST_TEXT_MM} mm of a page side "
                              f"of {size / Mm(1):.0f} mm for the text. Make them smaller.")


def _choice(given: dict, field: str, options: dict):
    value = given[field]
    if not isinstance(value, str) or value not in options:
        raise Refused(f'field "{field}" must be one of {_names(options)}, not {_shown(value)}.')
    return options[value]


# ---------------------------------------------------------------- lists

class Lists:
    """The lists of one tool call: names to definitions, and which ``w:num`` a new paragraph gets."""

    def __init__(self, document, define: dict[str, list[str]] | None = None):
        self._document = document
        self._read_at = None        # the size of the numbering part when it was last read
        if define is not None and not isinstance(define, dict):
            raise Refused('lists must be an object: a name for each list, and its patterns, one per level, as '
                          'in {"clauses": ["1.", "1.1", "(a)"]}.')
        for name, patterns in (define or {}).items():
            with _at(f"list {_shown(name)}"):
                _check_definition(name, patterns)
                root = self._root()
                if root is None:
                    root = _add_numbering_part(self._document)
                add_definition(root, name, patterns)

    def number(self, p, name: str | None, level: int | None, restart: bool, before) -> None:
        """Put ``p`` in a list: the one named, at ``level`` (default 1), or with ``level`` alone the one of
        the nearest numbered paragraph in ``before``, the paragraphs that come before ``p`` in the document."""
        self._read()
        if name is None:
            nearest = self._nearest(before)
            if nearest is None:
                raise Refused('field "level": there is no numbered paragraph before this one whose list it '
                              'could join. Name the list in the field "list".')
            self._check_level(nearest.list, level)
            abstract_id = nearest.abstract_id
        else:
            level = 1 if level is None else level
            self._check_level(name, level)
            abstract_id = self._definition(name)
            nearest = None if restart else self._nearest(before, abstract_id)
        if restart:
            num_id = num_for(self._root(), abstract_id, restart_level=level - 1)
        else:
            num_id = nearest.num_id if nearest else num_for(self._root(), abstract_id)
        num_pr = p.get_or_add_pPr().get_or_add_numPr()
        num_pr.get_or_add_ilvl().val = level - 1
        num_pr.get_or_add_numId().val = num_id

    def _root(self):
        """The root of the numbering part, None when the document has no such part."""
        try:
            return self._document.part.part_related_by(RT.NUMBERING).element
        except KeyError:
            return None

    def _read(self) -> None:
        """Read the numbering part, again when definitions or instances were added since."""
        root = self._root()
        size = -1 if root is None else len(root)
        if size == self._read_at:
            return
        self._numbering = Numbering(root, self._document.styles.element)
        self._patterns = self._numbering.lists()
        self._read_at = size

    def _nearest(self, before, abstract_id: int | None = None):
        """The list membership (``numbering.Number``) of the last paragraph in ``before`` that is numbered
        (in this definition); None when there is none. The number itself is not computed here."""
        for p in reversed(before):
            (found,) = self._numbering.compute([p])
            if found.numbered and abstract_id in (None, found.abstract_id):
                return found
        return None

    def _check_level(self, name: str, level: int) -> None:
        patterns = self._patterns.get(name, PRESETS.get(name))
        if patterns is None:
            raise Refused(f'field "list": there is no list {_shown(name)}. The lists of this document: '
                          f"{_names(self._patterns)}. Made on first use: {_names(PRESETS)}. Any other list is "
                          f"defined in lists.")
        if not 1 <= level <= len(patterns):
            raise Refused(f'field "level": list {_shown(name)} has no level {_shown(level)}; its levels are 1 to '
                          f"{len(patterns)} ({_names(patterns)}).")

    def _definition(self, name: str) -> int:
        abstract_id = self._numbering.abstract_id(name)
        if abstract_id is None:
            root = self._root()
            if root is None:
                root = _add_numbering_part(self._document)
            abstract_id = add_definition(root, name, PRESETS[name])
            self._read()
        return abstract_id


def _check_definition(name, patterns) -> None:
    """What ``add_definition`` takes for granted, and would write into the file as it stands."""
    if not isinstance(name, str) or not name.strip():
        raise Refused("the name is empty. Give the list a name.")
    with _at("the name"):
        inline.parse(_literal(name))
    if not isinstance(patterns, list) or not patterns:
        raise Refused(f'needs a list of patterns, one per level, as in ["1.", "1.1", "(a)"], not {_shown(patterns)}.')
    for level, pattern in enumerate(patterns, 1):
        with _at(f"level {level}"):
            if not isinstance(pattern, str) or not pattern:
                raise Refused(f"a pattern is a text that shows the level's first number, as in 1. or (a), not "
                              f"{_shown(pattern)}.")
            inline.parse(_literal(pattern))
            if re.search(r"%\d", pattern):
                raise Refused(f"the pattern {_shown(pattern)} has a % before a digit, which Word reads as a "
                              f"counter. Write the number itself, or put a space between them.")


def _literal(text: str) -> str:
    """The text with no marks in it, so that ``inline.parse`` checks its characters only."""
    return text.replace("<", "")


def _add_numbering_part(document):
    root = parse_xml(f'<w:numbering {nsdecls("w")}/>')
    part = NumberingPart(PackURI("/word/numbering.xml"), CT.WML_NUMBERING, root, document.part.package)
    document.part.relate_to(part, RT.NUMBERING)
    return root


# ---------------------------------------------------------------- checking blocks

def check_blocks(document, blocks: list) -> None:
    """Refuse the first mistake in ``blocks`` that can be known without building, naming block and field."""
    _check_blocks(blocks, _Styles(document))


def _check_blocks(blocks, styles: _Styles) -> None:
    if not isinstance(blocks, list):
        raise Refused("blocks must be a list of blocks, each an object.")
    for n, block in enumerate(blocks, 1):
        with _at(f"block {n}"):
            _check_block(block, styles)
            if n > 1 and block.get("type") == blocks[n - 2].get("type") == "table":
                raise Refused("a table directly after a table; Word would join them. Put a paragraph between "
                              "them, an empty one will do.")


class _Styles:
    """The document's paragraph and table styles by the name Word shows; read once per call."""

    def __init__(self, document):
        self._by_kind = {WD_STYLE_TYPE.PARAGRAPH: {}, WD_STYLE_TYPE.TABLE: {}}
        for style in document.styles:
            if style.type in self._by_kind and style.name:
                self._by_kind[style.type].setdefault(style.name, style)

    def find(self, name: str, kind):
        """The style of that name, exactly or else whatever its case; None when there is none."""
        known = self._by_kind[kind]
        return known.get(name) or next((s for n, s in known.items() if n.lower() == name.lower()), None)

    def check(self, block: dict, kind, what: str) -> None:
        if "style" not in block:
            return
        name = block["style"]
        if not isinstance(name, str) or self.find(name, kind) is None:
            raise Refused(f'field "style": the document has no {what} style {_shown(name)}. Its {what} styles: '
                          f"{_names(self._by_kind[kind])}.")


def _check_block(block, styles: _Styles) -> None:
    if not isinstance(block, dict):
        raise Refused(f"a block is an object with fields such as text or type, not {_shown(block)}.")
    kind = block.get("type", "paragraph")
    if not isinstance(kind, str) or kind not in _FIELDS:
        raise Refused(f'field "type" must be one of {_names(_FIELDS)}, not {_shown(kind)}.')
    _refuse_unknown(block, ("type", *_FIELDS[kind]), f"in a {kind} block, field")
    if kind == "paragraph":
        _check_paragraph(block, styles)
    elif kind == "table":
        _check_table(block, styles)


def _check_paragraph(block: dict, styles: _Styles) -> None:
    _check_text(block.get("text", ""))
    styles.check(block, WD_STYLE_TYPE.PARAGRAPH, "paragraph")
    if "list" in block and (not isinstance(block["list"], str) or not block["list"]):
        raise Refused(f'field "list" must be the name of a list, not {_shown(block["list"])}.')
    if "level" in block and (type(block["level"]) is not int or not 1 <= block["level"] <= 9):
        raise Refused(f'field "level" must be a whole number, 1 to 9, not {_shown(block["level"])}.')
    for field in ("restart", "keep_with_next", "page_break_before"):
        _check_boolean(block, field)
    if block.get("restart") and "list" not in block and "level" not in block:
        raise Refused('field "restart" needs the field "list": the list that starts again.')
    if "align" in block:
        _choice(block, "align", _ALIGN)


def _check_text(text) -> None:
    with _at('field "text"'):
        if not isinstance(text, str):
            raise Refused(f"must be a text, not {_shown(text)}.")
        inline.parse(text)


def _check_boolean(block: dict, field: str) -> None:
    if not isinstance(block.get(field, False), bool):
        raise Refused(f'field "{field}" must be true or false, not {_shown(block[field])}.')


def _check_table(block: dict, styles: _Styles) -> None:
    rows = block.get("rows")
    with _at('field "rows"'):
        if not isinstance(rows, list) or not rows:
            raise Refused("a table needs a list of rows, each a list of cells, with at least one row.")
        for r, row in enumerate(rows, 1):
            if not isinstance(row, list) or not row:
                raise Refused(f"row {r} must be a list with at least one cell, not {_shown(row)}.")
            if len(row) != len(rows[0]):
                raise Refused(f"row {r} has {len(row)} cells and row 1 has {len(rows[0])}. Give every row the "
                              f"same number; an empty cell is an empty text.")
            for c, cell in enumerate(row, 1):
                with _at(f"row {r}, cell {c}"):
                    _check_cell(cell, styles)
        if len(rows[0]) > _WORD_MAX_COLUMNS:
            raise Refused(f"{len(rows[0])} columns; Word takes at most {_WORD_MAX_COLUMNS}.")
    _check_boolean(block, "borders")
    _check_boolean(block, "keep_together")
    styles.check(block, WD_STYLE_TYPE.TABLE, "table")
    if "widths_mm" in block:
        _check_widths(block["widths_mm"], len(rows[0]))


def _check_cell(cell, styles: _Styles) -> None:
    if isinstance(cell, str):
        inline.parse(cell)
        return
    if not isinstance(cell, list):
        raise Refused(f"a cell is a text, or a list of texts and paragraph blocks, not {_shown(cell)}.")
    for n, member in enumerate(cell, 1):
        with _at(f"paragraph {n}"):
            if isinstance(member, str):
                inline.parse(member)
            elif isinstance(member, dict) and member.get("type", "paragraph") != "paragraph":
                raise Refused(f"a cell holds paragraphs only, not a block of type {_shown(member['type'])}.")
            else:
                _check_block(member, styles)


def _check_widths(widths, columns: int) -> None:
    with _at('field "widths_mm"'):
        if not isinstance(widths, list):
            raise Refused(f"must be a list of widths in millimetres, one per column, not {_shown(widths)}.")
        if len(widths) != columns:
            raise Refused(f"has {len(widths)} widths for {columns} columns. Give one per column.")
        for width in widths:
            if not _is_number(width) or not 1 <= width <= _WORD_MAX_MM:
                raise Refused(f"a width is a number of millimetres from 1 to {_WORD_MAX_MM}, not {_shown(width)}.")
        if sum(widths) > _WORD_MAX_MM:
            raise Refused(f"the widths add up to {sum(widths):g} mm; Word takes at most {_WORD_MAX_MM}.")


# ---------------------------------------------------------------- blocks -> elements

def make(document, blocks: list, lists: Lists, before: list) -> list:
    """The new ``w:p`` and ``w:tbl`` elements the blocks say, detached, in order. ``before``: the paragraphs
    that will come before them in the document."""
    maker = _Maker(document, lists, list(before))
    _check_blocks(blocks, maker.styles)
    elements = []
    for n, block in enumerate(blocks, 1):
        with _at(f"block {n}"):
            elements.append(maker.block(block))
    return elements


def append(document, elements: list) -> None:
    """Put the elements at the end of the body, before its final section properties."""
    body = document.element.body
    last = _final_section(body)
    for element in elements:
        if last is None:
            body.append(element)
        else:
            last.addprevious(element)


class _Maker:
    """What the blocks of one call share: the styles, the lists and the paragraphs so far."""

    def __init__(self, document, lists: Lists, before: list):
        self.document, self.lists, self.before = document, lists, before
        self.styles = _Styles(document)

    def block(self, block: dict):
        kind = block.get("type", "paragraph")
        if kind == "table":
            return self.table(block)
        if kind == "page_break":
            return self.page_break()
        return self.paragraph(block)

    def page_break(self):
        p, r, br = (OxmlElement(f"w:{name}") for name in ("p", "r", "br"))
        br.set(qn("w:type"), "page")
        r.append(br)
        p.append(r)
        self.before.append(p)
        return p

    def paragraph(self, block: dict, keep_with_next: bool = False):
        p = OxmlElement("w:p")
        paragraph = Paragraph(p, self.document._body)
        if "style" in block:
            paragraph.style = self.styles.find(block["style"], WD_STYLE_TYPE.PARAGRAPH)
        if "align" in block:
            paragraph.alignment = _ALIGN[block["align"]]
        if keep_with_next or block.get("keep_with_next"):
            paragraph.paragraph_format.keep_with_next = True
        if block.get("page_break_before"):
            paragraph.paragraph_format.page_break_before = True
        if "list" in block or "level" in block:
            self.lists.number(p, block.get("list"), block.get("level"), block.get("restart", False), self.before)
        for run in inline.new_runs(inline.parse(block.get("text", "")), None):
            p.append(run)
        self.before.append(p)
        return p

    def table(self, block: dict):
        rows = block["rows"]
        together = block.get("keep_together", False)
        widths = self.widths(block, len(rows[0]))
        tbl = OxmlElement("w:tbl")
        tbl.append(self.table_properties(block, sum(widths)))
        grid = _child(tbl, "tblGrid")
        for width in widths:
            _child(grid, "gridCol", w=width)
        for r, row in enumerate(rows, 1):
            tr = _child(tbl, "tr")
            if together:
                _child(_child(tr, "trPr"), "cantSplit")
            for cell, width in zip(row, widths):
                tc = _child(tr, "tc")
                _child(_child(tc, "tcPr"), "tcW", w=width, type="dxa")
                # a cell must hold a paragraph, so an empty list gives an empty one
                for member in (cell or [""]) if isinstance(cell, list) else [cell]:
                    member = {"text": member} if isinstance(member, str) else member
                    tc.append(self.paragraph(member, keep_with_next=together and r < len(rows)))
        return tbl

    def table_properties(self, block: dict, width: int):
        properties = OxmlElement("w:tblPr")
        if "style" in block:
            _child(properties, "tblStyle", val=self.styles.find(block["style"], WD_STYLE_TYPE.TABLE).style_id)
        _child(properties, "tblW", w=width, type="dxa")
        if block.get("borders", True):
            borders = _child(properties, "tblBorders")
            for side in _BORDERS:
                _child(borders, side, val="single", sz=4, space=0, color="auto")
        _child(properties, "tblLayout", type="fixed")
        return properties

    def widths(self, block: dict, columns: int) -> list[int]:
        """The column widths in twips: those given, or equal ones that fill the text width exactly."""
        if "widths_mm" in block:
            return [round(width * TWIPS_PER_MM) for width in block["widths_mm"]]
        edges = [round(self.text_width() * c / columns) for c in range(columns + 1)]
        return [right - left for left, right in zip(edges, edges[1:])]

    def text_width(self) -> int:
        """The text width, in twips, of the section the next element lands in: each paragraph before it
        that carries section properties ends one section."""
        ended = sum(p.find(f'{qn("w:pPr")}/{W_SECT_PR}') is not None for p in self.before)
        sections = self.document.sections
        if not len(sections):
            return _FALLBACK_TEXT_WIDTH
        section = sections[min(ended, len(sections) - 1)]
        sides = (section.page_width, section.left_margin, section.right_margin)
        if None in sides:
            return _FALLBACK_TEXT_WIDTH
        gutter = 0 if _gutter_at_top(self.document) else section.gutter or 0
        width = round((sides[0] - sides[1] - sides[2] - gutter) / Twips(1))
        return width if width > 0 else _FALLBACK_TEXT_WIDTH


def _gutter_at_top(document) -> bool:
    try:    # not document.settings, which adds the part to a document that has none
        settings = document.part.part_related_by(RT.SETTINGS).element
    except KeyError:
        return False
    return wml.on_off(settings.find(qn("w:gutterAtTop")))


def _child(parent, tag: str, **attributes):
    el = OxmlElement(f"w:{tag}", attrs={qn(f"w:{key}"): str(value) for key, value in attributes.items()})
    parent.append(el)
    return el
