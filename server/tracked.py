"""Write Word revisions without removing old runs, review marks or paragraph properties.

One Ids gives a call its new ids, above every id of the package, for revisions and for the formatting
changes of split runs alike; one Marker signs and dates the revisions of a tracked call.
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


class Ids:
    """New ``w:id`` values for one call, above every id of the package, whichever part it is in. The
    package is read when the first is asked for, so a call that needs none does not read it."""

    def __init__(self, document):
        self._document = document
        self._last = None

    def next_id(self) -> str:
        if self._last is None:
            self._last = max(0, max(_ids(self._document), default=0))
        self._last += 1
        return str(self._last)


class Marker:
    """Author, date and new ids for the tracked changes of one call; the ids are the call's (``ids``)."""

    def __init__(self, document, author: str, now: datetime | None = None, ids: Ids | None = None):
        try:
            OxmlElement("w:ins", attrs={qn("w:author"): author})
        except ValueError:
            raise Refused("The author name contains a character Word cannot store. Remove it.") from None
        self.author = author
        instant = now or datetime.now(timezone.utc)
        self.date = instant.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.changes = 0
        self._ids = ids or Ids(document)

    def next_id(self) -> str:
        return self._ids.next_id()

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
    """Runs that stand side by side share one ``w:ins``."""
    change = None
    for child in list(p):
        if child.tag != W_R:
            change = None
            continue
        if change is None:
            change = marker.ins()
            child.addprevious(change)
        change.append(child)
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
    runs = list(_runs(p, where))
    for run in runs:
        if any(reference.getparent() is not run for reference in run.iter(W_COMMENT_REFERENCE)):
            # only a reference that is a child of the run can be kept out of the deletion
            raise Refused(f"{where} holds a comment's mark inside another element, where this plugin cannot "
                          "keep it out of a deletion; change it in a call without `track`.")
    return runs


def _delete_runs(runs, marker):
    """Mark the runs, given in document order, as deleted where they stand, and return the first mark. No
    run is moved past anything: the runs of a stretch that stand side by side share one ``w:del``, and
    whatever stands between two runs (the anchor of a comment or a bookmark, the edge of a link or of
    someone's insertion) begins a new one, so that rejecting gives back every run in its place."""
    first = change = None
    for run in runs:
        if change is None or run.getprevious() is not change:
            change = marker.dele()
            run.addprevious(change)
            first = change if first is None else first
        for child in run:
            if child.tag == W_T:
                child.tag = qn("w:delText")
            elif child.tag == W_INSTR_TEXT:
                child.tag = qn("w:delInstrText")
        change.append(run)
    return first


def _cut_at_references(run, marker) -> list:
    """Cut a run that holds references and other content at each reference, in the order its content
    stands: each stretch of other content becomes a run of its own, each stretch of references a run of its
    own between them, all with the run's properties. Nothing changes place, so no rule is needed for where
    the text of a run begins. Returns the runs that hold the other content, the ones to delete."""
    stretches = []      # [is a reference, [children]], in order
    for child in run:
        if child.tag == W_RPR:
            continue
        if not isinstance(child.tag, str):          # an XML comment goes with what stands before it
            if stretches:
                stretches[-1][1].append(child)
            continue
        reference = child.tag == W_COMMENT_REFERENCE
        if not stretches or stretches[-1][0] != reference:
            stretches.append([reference, []])
        stretches[-1][1].append(child)
    props = run.find(W_RPR)
    pieces, last = [], run
    for k, (reference, children) in enumerate(stretches):
        piece = run
        if k:
            piece = OxmlElement("w:r")
            if props is not None:
                piece.append(deepcopy(props))
                for change in piece.iter(W_RPR_CHANGE):
                    change.set(_ID, marker.next_id())
            piece.extend(children)
            last.addnext(piece)
            last = piece
        if not reference:
            pieces.append(piece)
    return pieces


def mark_deleted(p, marker, *, mark: bool = True) -> None:
    for run in check_deletion(p, mark=mark):
        if run.find(W_COMMENT_REFERENCE) is None:
            _delete_runs([run], marker)
        elif not all(child.tag in (W_RPR, W_COMMENT_REFERENCE) for child in run):
            for piece in _cut_at_references(run, marker):
                _delete_runs([piece], marker)
    if mark:
        _paragraph_mark(p, marker.dele())


def replace_paragraph(p, pieces, marker) -> None:
    runs = inline.new_runs(pieces, inline.base_properties(p))
    mark_deleted(p, marker, mark=False)
    if runs:
        change = marker.ins()
        change.extend(runs)
        p.insert(_place_of_new_text(p), change)


_STARTS = {qn("w:bookmarkStart"), qn("w:commentRangeStart")}


def _place_of_new_text(p) -> int:
    """After every range start of the paragraph and before the first range end that follows them, so that a
    comment or bookmark covers the new text once the change is accepted, as it does after a plain edit.
    With no such end: at the end, before the comment references."""
    children = list(p)
    after_starts = 1 + max((k for k, child in enumerate(children) if child.tag in _STARTS), default=-1)
    for k in range(after_starts, len(children)):
        if children[k].tag in _ENDS:
            return k
    at = len(children)
    while at > after_starts and children[at - 1].find(W_COMMENT_REFERENCE) is not None:
        at -= 1
    return at


def replace_runs(runs: list, new_text: str, marker) -> None:
    """Mark the runs as deleted where they stand and put ``new_text`` as an insertion after the first
    stretch of them."""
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
