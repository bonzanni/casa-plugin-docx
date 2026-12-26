"""The check every file the plugin stores or hands out passes first.

:func:`faults` looks for what makes Word repair or refuse a file: a part without a content
type, a relationship that leads nowhere, a style, list, header or comment that is named and
not there, an id used twice. A file from outside may arrive with such faults, and Word lives
with many of them, so :func:`check` can be given the version before: only a fault that one
did not have fails. That is then the plugin's own fault, never the agent's, so it is a
:class:`CheckFailed` and not a refusal. Passing does not prove that Word opens the file;
the tests that ask Word do.

A fault is one sentence that names the part and the id concerned and nothing that a load
and save changes, so the same fault reads the same in two versions of a document.
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
import zlib
from typing import Iterator
from urllib.parse import unquote

import docx
from docx.oxml.ns import qn
from lxml import etree

import intake

_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_UNREADABLE = (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, OSError, RuntimeError, ValueError)
_W_ID, _W_VAL, _R_ID = qn("w:id"), qn("w:val"), qn("r:id")

_STYLE_USES = {qn("w:pStyle"): "paragraph", qn("w:rStyle"): "character", qn("w:tblStyle"): "table"}
_REFERENCES = {qn("w:headerReference"): ("header", qn("w:hdr")), qn("w:footerReference"): ("footer", qn("w:ftr"))}
_DECIMAL = re.compile(r"([+-]?)([0-9]+)", re.ASCII)
_COMMENT_MARKS = {qn(f"w:{n}") for n in ("commentRangeStart", "commentRangeEnd", "commentReference")}
_CHANGES = {qn(f"w:{n}") for n in (
    "ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblGridChange",
    "tblPrExChange", "trPrChange", "tcPrChange", "numberingChange", "cellIns", "cellDel", "cellMerge")}


class CheckFailed(Exception):
    """The file fails the check; ``what`` is one sentence."""

    def __init__(self, what: str) -> None:
        super().__init__(what)
        self.what = what


def check(data: bytes, baseline: bytes | None = None) -> None:
    """Raise :class:`CheckFailed` for the first fault of ``data`` that ``baseline``, the version
    before, does not have too; without a baseline, for the first fault. A file that does not
    open again with python-docx always fails."""
    found = faults(data)
    if found:
        known = set() if baseline is None else set(faults(baseline))
        for what in found:
            if what not in known:
                raise CheckFailed(what)
    try:
        docx.Document(io.BytesIO(data))
    except Exception as exc:
        raise CheckFailed(f"The file does not open again ({type(exc).__name__}).") from None


def faults(data: bytes) -> list[str]:
    """Every fault of the package ``data``, each once, always in the same order."""
    try:
        parts, found = _read_parts(data)
    except _UNREADABLE:
        return ["The file is not a sound ZIP archive."]
    return list(dict.fromkeys([*found, *_package_faults(parts)]))


def _package_faults(parts: dict[str, bytes]) -> Iterator[str]:
    trees: dict[str, etree._Element] = {}
    yield from _parse(parts, trees)
    rels: dict[str, dict] = {}
    for name in trees:
        if name.endswith(".rels"):
            yield from _read_relationships(name, trees[name], rels.setdefault(_source(name), {}))
    yield from _target_faults(rels, parts)
    main = next((target for kind, target in rels.get("", {}).values() if kind == f"{_R}/officeDocument"), None)
    if main not in trees:
        yield "The package has no main document part."
        return
    related = {kind: sorted({t for k, t in rels.get(main, {}).values() if k == f"{_R}/{kind}" and t in trees})
               for kind in ("styles", "numbering", "comments", "header", "footer")}
    names = [main, *related["header"], *related["footer"]]
    yield from _style_and_number_faults(trees, related, names)
    yield from _reference_faults(main, trees, rels.get(main, {}))
    yield from _comment_and_change_faults(trees, related, names)
    body = trees[main].find(qn("w:body"))
    if body is None or not len(body) or body[-1].tag != qn("w:sectPr"):
        yield f"The body of {main} does not end with its section properties."


def strip_directory_entries(data: bytes) -> bytes:
    """The same package without ZIP directory entries, everything else equal and in order."""
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        infos = zf.infolist()
        if not any(info.is_dir() for info in infos):
            return data
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as new:
            for info in infos:
                if not info.is_dir():
                    entry = zipfile.ZipInfo(info.filename, info.date_time)
                    entry.compress_type, entry.external_attr = info.compress_type, info.external_attr
                    new.writestr(entry, zf.read(info))
    return out.getvalue()


def _read_parts(data: bytes) -> tuple[dict[str, bytes], list[str]]:
    """The parts in the order of their names, and the faults of the archive itself."""
    parts: dict[str, bytes] = {}
    found = []
    seen: set[str] = set()
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        for info in sorted(zf.infolist(), key=lambda info: info.filename):
            if info.is_dir():
                found.append(f"The package has a directory entry ({info.filename}).")
                continue
            if info.filename.lower() in seen:
                found.append(f"The package holds {info.filename} twice.")
            seen.add(info.filename.lower())
            parts[info.filename] = zf.read(info)
    return parts, found


def _parse(parts: dict[str, bytes], trees: dict[str, etree._Element]) -> Iterator[str]:
    """Fill ``trees`` with every XML part's root element."""
    if intake.CONTENT_TYPES not in parts:
        yield f"The package has no {intake.CONTENT_TYPES}."
        return
    try:
        types = intake.read_content_types(parts[intake.CONTENT_TYPES])
    except etree.XMLSyntaxError:
        yield f"The part {intake.CONTENT_TYPES} is not well-formed XML."
        return
    for name, data in parts.items():
        if name == intake.CONTENT_TYPES:
            continue
        kind = types.of(name)
        if not kind:
            yield f"The part {name} has no content type."
        if intake.is_xml(name, kind):
            try:
                trees[name] = etree.fromstring(data, intake.xml_parser())
            except etree.XMLSyntaxError:
                yield f"The part {name} is not well-formed XML."


# -- relationships ----------------------------------------------------------

def _source(rels_name: str) -> str:
    """The part a ``.rels`` part speaks for: ``word/_rels/document.xml.rels`` -> ``word/document.xml``;
    the package's own gives ``""``."""
    folder, name = posixpath.split(rels_name)
    return posixpath.join(posixpath.dirname(folder), name[:-len(".rels")])


def _read_relationships(rels_name: str, root, found: dict[str, tuple[str, str | None]]) -> Iterator[str]:
    """Fill ``found`` with ``{id: (type, target part)}``; the target is None for one outside the package."""
    source = _source(rels_name)
    for rel in root.iter(_REL):
        target = None
        if rel.get("TargetMode") != "External":
            path = unquote(rel.get("Target", "").partition("#")[0])
            target = posixpath.normpath(posixpath.join("/", posixpath.dirname(source), path)).lstrip("/") \
                if path else source
        if rel.get("Id") in found:
            yield f"{rels_name} has the relationship id {rel.get('Id')} twice."
        found[rel.get("Id")] = (rel.get("Type"), target)


def _target_faults(rels: dict, parts: dict[str, bytes]) -> Iterator[str]:
    for source, found in rels.items():
        for r_id, (_, target) in found.items():
            if target is not None and target not in parts:
                yield (f"The relationship {r_id} of {source or 'the package'} leads to {target}, which is not in "
                       "the package.")


def _reference_faults(name: str, trees: dict, rels: dict) -> Iterator[str]:
    for el in trees[name].iter(*_REFERENCES):
        kind, root = _REFERENCES[el.tag]
        reltype, target = rels.get(el.get(_R_ID), (None, None))
        if reltype != f"{_R}/{kind}" or target not in trees or trees[target].tag != root:
            yield f"A section of {name} names a {kind} ({el.get(_R_ID)}) that is not a {kind} part of the package."


# -- styles, numbers, comments ----------------------------------------------

def _number(value: str | None) -> str | None:
    """An id as Word compares it: a decimal number in its shortest form (``01`` is ``1``), anything
    else as it stands."""
    match = _DECIMAL.fullmatch((value or "").strip())
    if match is None:
        return value
    sign, digits = match[1], match[2].lstrip("0") or "0"
    return "-" + digits if sign == "-" and digits != "0" else digits


def _ids(trees: dict, names: list[str], tag: str, attribute: str) -> list[str | None]:
    return [_number(el.get(attribute)) for name in names for el in trees[name].iter(qn(tag))]


def _style_and_number_faults(trees: dict, related: dict, names: list[str]) -> Iterator[str]:
    styles = {(el.get(qn("w:type"), "paragraph"), el.get(qn("w:styleId")))
              for name in related["styles"] for el in trees[name].iter(qn("w:style"))}
    nums = set(_ids(trees, related["numbering"], "w:num", qn("w:numId")))
    for name in names:
        for el in trees[name].iter(*_STYLE_USES, qn("w:numId")):
            kind = _STYLE_USES.get(el.tag)
            value = el.get(_W_VAL) if kind else _number(el.get(_W_VAL))
            if kind is not None and (kind, value) not in styles:
                yield f"{name} uses the {kind} style {value}, which the file does not have."
            elif kind is None and value != "0" and value not in nums:
                yield f"{name} uses the list w:num {value}, which the file does not have."
    definitions = set(_ids(trees, related["numbering"], "w:abstractNum", qn("w:abstractNumId")))
    for name in related["numbering"]:
        for num in trees[name].iter(qn("w:num")):
            link = num.find(qn("w:abstractNumId"))
            value = None if link is None else _number(link.get(_W_VAL))
            if value not in definitions:
                yield (f"The list w:num {_number(num.get(qn('w:numId')))} of {name} names the definition {value}, which the "
                       "file does not have.")


def _comment_and_change_faults(trees: dict, related: dict, names: list[str]) -> Iterator[str]:
    for name in related["comments"]:
        yield from _repeated(_ids(trees, [name], "w:comment", _W_ID), "comment id", name)
    comments = set(_ids(trees, related["comments"], "w:comment", _W_ID))
    for name in names:
        for el in trees[name].iter(*_COMMENT_MARKS):
            comment = _number(el.get(_W_ID))
            if comment not in comments:
                yield f"{name} marks the comment {comment}, which the file does not have."
        # Word writes a text box twice, the second time as a fallback for old readers, with the same ids.
        yield from _repeated([_number(el.get(_W_ID)) for el in trees[name].iter(*_CHANGES)
                              if next(el.iterancestors(_FALLBACK), None) is None], "tracked change id", name)


def _repeated(ids: list[str], what: str, where: str) -> Iterator[str]:
    seen: set[str] = set()
    for one in ids:
        if one in seen:
            yield f"The {what} {one} is used more than once in {where}."
        seen.add(one)
