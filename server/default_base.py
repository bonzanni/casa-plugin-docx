"""The look of a document built without a base file.

Built in code from python-docx's own template, so no Word file is tracked: A4, 25 mm
margins, Arial throughout, black headings, no theme font or colour on the styles named
here, no header or footer.
"""
from __future__ import annotations

import copy
import io
from datetime import datetime, timezone

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt

FONT = "Arial"
PAGE_MM, MARGIN_MM = (210, 297), 25
BLACK, GREY = "000000", "595959"

# style -> size in points, bold, colour (None: the reader's default)
STYLES = {
    "Normal": (11, False, None),
    "Title": (16, True, BLACK),
    "Subtitle": (11, False, GREY),
    "Heading 1": (14, True, BLACK),
    "Heading 2": (12, True, BLACK),
    "Heading 3": (11, True, BLACK),
}


def build() -> bytes:
    """The bytes of an empty document with this look."""
    document = docx.Document()
    _set_page(document.sections[0])
    for name, look in STYLES.items():
        _set_style(document.styles, name, *look)
    normal = document.styles["Normal"].paragraph_format
    normal.line_spacing, normal.space_after = 1.15, Pt(6)
    for name in ("Heading 1", "Heading 2", "Heading 3"):
        document.styles[name].paragraph_format.keep_with_next = True
    document.settings.element.find(qn("w:zoom")).set(qn("w:percent"), "100")   # the schema requires it
    _set_properties(document.core_properties)
    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def _set_page(section) -> None:
    section.page_width, section.page_height = (Mm(side) for side in PAGE_MM)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Mm(MARGIN_MM)


def _set_style(styles, name: str, size: int, bold: bool, colour: str | None) -> None:
    """Give a style, and the character style linked to it, exactly this look."""
    rpr = parse_xml(
        f'<w:rPr {nsdecls("w")}>'
        f'<w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:eastAsia="{FONT}" w:cs="{FONT}"/>'
        + ("<w:b/><w:bCs/>" if bold else "")
        + (f'<w:color w:val="{colour}"/>' if colour else "")
        + f'<w:sz w:val="{2 * size}"/><w:szCs w:val="{2 * size}"/></w:rPr>')
    style = styles[name].element
    _replace_rpr(style, rpr)
    link = style.find(qn("w:link"))
    if link is not None:
        _replace_rpr(styles.element.get_by_id(link.get(qn("w:val"))), copy.deepcopy(rpr))
    ppr = style.pPr
    if ppr is not None:
        # The template's coloured line under a title, and a list level on Subtitle that belongs to no list.
        for tag in ("w:pBdr", "w:numPr"):
            for el in ppr.findall(qn(tag)):
                ppr.remove(el)


def _replace_rpr(style, rpr) -> None:
    old = style.get_or_add_rPr()
    style.replace(old, rpr)


def _set_properties(properties) -> None:
    """The template says it was made by the library in 2013; a new document says neither."""
    properties.author = properties.comments = ""
    properties.created = properties.modified = datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)
