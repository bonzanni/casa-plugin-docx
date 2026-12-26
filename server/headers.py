"""Read the first section and write header or footer text across all sections.

Reads never create missing parts. A write checks first-page copies before changing
any section and keeps paragraph properties, anchors and subsequent blocks.
"""
from __future__ import annotations

from copy import deepcopy

from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn

import inline
import wml
from refusal import Refused

KINDS = ("first", "other", "even")
_PREFIX = {"first": "first_page_", "other": "", "even": "even_page_"}
_START = {qn("w:bookmarkStart"), qn("w:commentRangeStart")}
_END = {qn("w:bookmarkEnd"), qn("w:commentRangeEnd")}
_REL = "{" + nsmap["r"] + "}"


def _story(section, which, kind):
    return getattr(section, _PREFIX[kind] + which)


def _existing(story):
    # Accessing .part on a missing definition would create one in section one.
    while story is not None and story.is_linked_to_previous:
        story = story._prior_headerfooter
    return None if story is None else story.part


def _first(root):
    return next((b for b in wml.block_children(root) if b.tag == wml.W_P), None)


def _text(p):
    return "" if p is None else inline.to_text(inline.read(p)[0])


def _active(section, even):
    if section.different_first_page_header_footer:
        yield "first"
    yield "other"
    if even:
        yield "even"


def read(document) -> dict:
    sections = document.sections
    section = sections[0]
    even = document.settings.odd_and_even_pages_header_footer
    result = {"header": {}, "footer": {}, "sections": len(sections)}
    for which in ("header", "footer"):
        for kind in _active(section, even):
            part = _existing(_story(section, which, kind))
            result[which][kind] = "" if part is None else _text(_first(part.element))
    return result


def _rewrite(p, pieces):
    old = inline.read(p)[1]
    runs = inline.new_runs(pieces, inline.base_properties(p))
    starts, ends = [], []
    for el in p.iterdescendants():
        if el.tag in _START:
            starts.append(el)
        elif el.tag in _END or (el.tag == qn("w:r") and el.find(qn("w:commentReference")) is not None):
            ends.append(el)
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)
    p.extend(starts + runs + ends)
    kept = inline.read(p)[1]
    return [name for name in old if name not in kept]


def _copy_blocks(source, target):
    target[:] = [deepcopy(child) for child in source]


def _local_part(story):
    """Make an inherited part local without losing the blocks outside the edit."""
    inherited = _existing(story) if story.is_linked_to_previous else None
    story.is_linked_to_previous = False
    part = story.part
    if inherited is not None:
        _copy_blocks(inherited.element, part.element)
        for rel in inherited.rels.values():
            target = rel.target_ref if rel.is_external else rel.target_part
            part.rels.add_relationship(rel.reltype, target, rel.rId, rel.is_external)
    return part


def _check_copy(section, which):
    source = _existing(_story(section, which, "other"))
    if source is not None and (source.rels or any(
            key.startswith(_REL) for el in source.element.iter() for key in el.attrib)):
        raise Refused(f"The {which} holds a picture or link this plugin cannot copy to a first-page "
                      f"{which}. Keep the same page settings or remove the picture or link first.")


def _copy_first(section, which, dropped):
    source = _existing(_story(section, which, "other"))
    first = _story(section, which, "first")
    old = [] if first.is_linked_to_previous else [_text(p) for p in wml.paragraphs(first.part.element)]
    first.is_linked_to_previous = False
    root = first.part.element
    if source is None:
        root[:] = [OxmlElement("w:p")]
    else:
        _copy_blocks(source.element, root)
    if any(old) and old != [_text(p) for p in wml.paragraphs(root)]:
        dropped.append({"part": which + ".first", "what": ["unused text"]})


def _set(document, which, values):
    if which not in ("header", "footer"):
        raise Refused("Choose header or footer.")
    even = document.settings.odd_and_even_pages_header_footer
    if "even" in values and not even:
        raise Refused("This document does not use separate even pages. Omit even or use all pages.")
    parsed = {kind: inline.parse(text) for kind, text in values.items()}
    split = values.get("first") != values.get("other")
    copies = ["footer" if which == "header" else "header"]
    if "other" in values and "first" not in values:
        copies.append(which)
    sections = list(document.sections)
    for section in sections:
        if split and not section.different_first_page_header_footer:
            for name in copies:
                _check_copy(section, name)

    dropped = []
    for section in sections:
        if split and not section.different_first_page_header_footer:
            for name in copies:
                _copy_first(section, name, dropped)
            section.different_first_page_header_footer = True

    # Finish all copies before changing any default a later section inherits.
    for section in sections:
        if "all" in values:
            active = set(_active(section, even))
            kinds = [kind for kind in KINDS if kind in active
                     or not _story(section, which, kind).is_linked_to_previous]
        else:
            kinds = values
        for kind in kinds:
            root = _local_part(_story(section, which, kind)).element
            p = _first(root)
            if p is None:
                p = OxmlElement("w:p")
                root.insert(0, p)
            lost = _rewrite(p, parsed["all"] if "all" in values else parsed[kind])
            if lost:
                dropped.append({"part": f"{which}.{kind}", "what": lost})
    return dropped


def set_text(document, which: str, text: str, pages: str = "all") -> list[dict]:
    if pages not in ("all", *KINDS) or not isinstance(text, str):
        raise Refused("Give text and choose all, first, other or even pages.")
    return _set(document, which, {pages: text})


def set_from_argument(document, which: str, value) -> list[dict]:
    if isinstance(value, str):
        return set_text(document, which, value)
    if not isinstance(value, dict) or not value or any(
            kind not in KINDS or not isinstance(text, str) for kind, text in value.items()):
        raise Refused("Give a text or a mapping of first, other or even to texts.")
    return _set(document, which, value)
