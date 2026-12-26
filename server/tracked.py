"""Write Word revisions without removing old runs, review marks or paragraph properties.

One Marker dates a call and allocates package-wide ids for both revisions and split formatting changes.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import datetime, timezone

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

import inline
import wml
from inline import W_COMMENT_REFERENCE, W_HYPERLINK, W_INSTR_TEXT, W_PPR, W_R, W_RPR, W_RPR_CHANGE, W_T, XML_SPACE
from refusal import Refused

_ID, _INS, _DEL = map(qn, ("w:id", "w:ins", "w:del"))
_ENDS = {qn("w:bookmarkEnd"), qn("w:commentRangeEnd")}
_KEEP = {W_PPR, _DEL, *_ENDS, *(qn("w:" + name) for name in (
    "bookmarkStart", "commentRangeStart", "proofErr", "permStart", "permEnd", "moveFromRangeStart",
    "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"))}
_KINDS = {qn("w:sdt"): "a content control", qn("w:fldSimple"): "a simple field",
          qn("m:oMath"): "an equation", qn("m:oMathPara"): "an equation",
          qn("w:moveFrom"): "a move", qn("w:moveTo"): "a move",
          qn("w:smartTag"): "a smart tag", qn("w:customXml"): "a custom XML element"}
UNSUPPORTED = "this kind of edit cannot be made as a tracked change; make it in a call without `track`."


def _roots(document):
    for part in document.part.package.parts:
        if hasattr(part, "element"):
            yield part.element
        elif part.content_type.endswith(("+xml", "/xml")):
            # python-docx keeps some stories, including footnotes, as opaque parts.
            yield etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False))


def _ids(document):
    for root in _roots(document):
        for el in root.iter():
            value = el.get(_ID)
            if value is not None:
                try:
                    yield int(value)
                except ValueError:
                    continue


def review_marks(p, kinds):
    """The inline reader deliberately leaves paragraph marks out of its list."""
    if wml.mark_change(p):
        kinds = [*kinds, "change"]
    return [kind for kind in ("comment", "change") if kind in kinds]


class Marker:
    """Author, date and fresh ids for the tracked changes of one call."""

    def __init__(self, document, author: str, now: datetime | None = None):
        try:
            OxmlElement("w:ins", attrs={qn("w:author"): author})
        except ValueError:
            raise Refused("The author name contains a character Word cannot store. Remove it.") from None
        self.author = author
        instant = now or datetime.now(timezone.utc)
        self.date = instant.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.changes = 0
        self._last = max(0, max(_ids(document), default=0))

    def next_id(self) -> str:
        self._last += 1
        return str(self._last)

    def _change(self, tag):
        self.changes += 1
        return OxmlElement(tag, attrs={_ID: self.next_id(), qn("w:author"): self.author, qn("w:date"): self.date})

    def ins(self):
        return self._change("w:ins")

    def dele(self):
        return self._change("w:del")


def _paragraph_mark(p, change):
    props = p.get_or_add_pPr()
    rpr = props.find(W_RPR)
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        props.insert_element_before(rpr, "w:sectPr", "w:pPrChange")
    after_ins = change.tag == _DEL and rpr.find(_INS) is not None
    rpr.insert(1 if after_ins else 0, change)


def mark_inserted(p, marker) -> None:
    for run in p.findall(W_R):
        change = marker.ins()
        run.addprevious(change)
        change.append(run)
    _paragraph_mark(p, marker.ins())


def _runs(container, where):
    for child in container:
        if not isinstance(child.tag, str) or child.tag in _KEEP:
            continue
        if child.tag == W_R:
            yield child
        elif child.tag in (W_HYPERLINK, _INS):
            yield from _runs(child, where)
        else:
            kind = _KINDS.get(child.tag, "an unsupported inline element")
            raise Refused(f"{where} holds {kind} that this plugin cannot mark as deleted; "
                          "delete it in a call without `track`.")


def check_deletion(p, *, mark=True, where="the paragraph") -> list:
    if mark and wml.mark_change(p) == "deleted":
        raise Refused(f"{where} is already deleted as a tracked change. Leave it out of the delete.")
    return list(_runs(p, where))


def _delete_runs(runs, marker):
    change = marker.dele()
    runs[0].addprevious(change)
    for run in runs:
        for child in run:
            if child.tag == W_T:
                child.tag = qn("w:delText")
            elif child.tag == W_INSTR_TEXT:
                child.tag = qn("w:delInstrText")
        change.append(run)
    return change


def _separate_reference(run, marker):
    """Leave a reference outside the deletion even when it shares a run with text."""
    reference = OxmlElement("w:r")
    props = run.find(W_RPR)
    if props is not None:
        reference.append(deepcopy(props))
        for change in reference.iter(W_RPR_CHANGE):
            change.set(_ID, marker.next_id())
    reference.extend(run.findall(W_COMMENT_REFERENCE))
    run.addnext(reference)


def mark_deleted(p, marker, *, mark: bool = True) -> None:
    for run in check_deletion(p, mark=mark):
        if run.find(W_COMMENT_REFERENCE) is not None:
            if all(child.tag in (W_RPR, W_COMMENT_REFERENCE) for child in run):
                continue
            _separate_reference(run, marker)
        _delete_runs([run], marker)
    if mark:
        _paragraph_mark(p, marker.dele())


def replace_paragraph(p, pieces, marker) -> None:
    runs = inline.new_runs(pieces, inline.base_properties(p))
    mark_deleted(p, marker, mark=False)
    if runs:
        change = marker.ins()
        change.extend(runs)
        at = len(p)
        while at and (p[at - 1].tag in _ENDS or p[at - 1].find(W_COMMENT_REFERENCE) is not None):
            at -= 1
        p.insert(at, change)


def replace_runs(runs: list, new_text: str, marker) -> None:
    removed = _delete_runs(runs, marker)
    if not new_text:
        return
    added = marker.ins()
    removed.addnext(added)
    run = OxmlElement("w:r")
    added.append(run)
    props = runs[0].find(W_RPR)
    if props is not None:
        props = deepcopy(props)
        for change in props.findall(W_RPR_CHANGE):
            props.remove(change)
        run.append(props)
    for k, text in enumerate(new_text.split("\t")):
        if k:
            run.append(OxmlElement("w:tab"))
        if text:
            el = OxmlElement("w:t", attrs={XML_SPACE: "preserve"})
            el.text = text
            run.append(el)
