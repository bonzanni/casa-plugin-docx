"""Documents and packages the tests build in code; no Word file is ever tracked."""
from __future__ import annotations

import io
import os
import zipfile

import docx
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

import casa_handoff


def saved(document) -> bytes:
    """The bytes of a python-docx document."""
    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def simple_docx(paragraphs: list[str] = ("One", "Two")) -> bytes:
    """A document of plain paragraphs on python-docx's default template."""
    document = docx.Document()
    for text in paragraphs:
        document.add_paragraph(text)
    return saved(document)


def marked_docx() -> bytes:
    """A document with a tracked deletion, a tracked insertion and a comment."""
    document = docx.Document()
    # python-docx marks a comment in this style and does not add it, as Word does
    document.styles.add_style("Comment Reference", WD_STYLE_TYPE.CHARACTER)
    commented = document.add_paragraph("The fee is EUR 5,000 per month.")
    changed = document.add_paragraph("Notice of ")
    by = 'w:author="Reviewer" w:date="2026-12-25T12:00:00Z"'
    changed._p.append(parse_xml(
        f'<w:del {nsdecls("w")} w:id="101" {by}><w:r><w:delText>thirty</w:delText></w:r></w:del>'))
    changed._p.append(parse_xml(
        f'<w:ins {nsdecls("w")} w:id="102" {by}><w:r><w:t>sixty</w:t></w:r></w:ins>'))
    changed.add_run(" days.")
    document.add_comment(runs=commented.runs, text="Is it indexed?", author="Reviewer", initials="R")
    return saved(document)


def in_handoff(tmp_root, name: str, data: bytes) -> str:
    """Publish ``data`` in a handoff folder under ``tmp_root``; returns the file's path."""
    root = str(tmp_root / "handoff")
    os.makedirs(root, exist_ok=True)
    os.environ[casa_handoff.HANDOFF_ENV] = root
    return casa_handoff.publish("test", name, data=data)["path"]


def files_under(root: str) -> list[str]:
    """Every regular file below ``root`` (an empty leftover directory does not count)."""
    return sorted(os.path.join(d, f) for d, _, names in os.walk(root) for f in names
                  if os.path.isfile(os.path.join(d, f)))


def zip_with(entries: dict[str, bytes]) -> bytes:
    """A ZIP of ``entries`` in the order given; a name ending in ``/`` is a directory entry."""
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in entries.items():
            zf.writestr(name, data)
    return out.getvalue()


def parts_of(data: bytes) -> dict[str, bytes]:
    """Every entry of a package by name, in the package's order."""
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return {info.filename: zf.read(info) for info in zf.infolist()}


def rezip(data: bytes, replace: dict[str, bytes | None]) -> bytes:
    """A copy of a package with parts replaced, added or, with ``None``, removed."""
    entries = {**parts_of(data), **replace}
    return zip_with({name: part for name, part in entries.items() if part is not None})
