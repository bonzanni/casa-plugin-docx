import io

import docx
import pytest
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

import default_base
import intake
import package_check
from fixtures import parts_of, saved

STYLES = {"Normal": (11, None), "Title": (16, True), "Subtitle": (11, None),
          "Heading 1": (14, True), "Heading 2": (12, True), "Heading 3": (11, True)}


@pytest.fixture
def base():
    return docx.Document(io.BytesIO(default_base.build()))


def test_it_passes_both_checks():
    data = default_base.build()
    intake.check(data)
    package_check.check(data)


def test_the_page_is_a4_with_25_mm_margins(base):
    (section,) = base.sections
    assert abs(section.page_width - Mm(210)) < Pt(1) and abs(section.page_height - Mm(297)) < Pt(1)
    for margin in (section.top_margin, section.bottom_margin, section.left_margin, section.right_margin):
        assert abs(margin - Mm(25)) < Pt(1)


def test_it_is_empty_with_no_header_or_footer(base):
    assert base.paragraphs == [] and base.tables == []
    names = parts_of(default_base.build())
    assert not [n for n in names if "header" in n or "footer" in n]
    assert base.sections[0].header.is_linked_to_previous and base.sections[0].footer.is_linked_to_previous


@pytest.mark.parametrize("name", STYLES)
def test_a_style_is_arial_at_its_size_with_no_theme(base, name):
    size, bold = STYLES[name]
    style = base.styles[name]
    fonts = style.element.rPr.rFonts
    assert {fonts.get(qn(f"w:{k}")) for k in ("ascii", "hAnsi", "eastAsia", "cs")} == {"Arial"}
    assert style.font.size == Pt(size) and style.font.bold is bold and not style.font.italic
    assert "heme" not in "".join(str(k) for el in style.element.iter() for k in el.attrib)


def test_colours_and_spacing(base):
    normal = base.styles["Normal"].paragraph_format
    assert (normal.line_spacing, normal.space_after) == (1.15, Pt(6))
    for name in ("Heading 1", "Heading 2", "Heading 3"):
        assert base.styles[name].font.color.rgb == RGBColor(0, 0, 0)
        assert base.styles[name].paragraph_format.keep_with_next is True
    grey = base.styles["Subtitle"].font.color.rgb
    assert grey[0] == grey[1] == grey[2] and 0 < grey[0] < 255


def test_the_linked_character_styles_look_the_same(base):
    by_id = {s.style_id: s for s in base.styles}
    for name in STYLES:
        link = base.styles[name].element.find(qn("w:link"))
        if link is not None:
            twin = by_id[link.get(qn("w:val"))].element
            assert docx.oxml.xmlchemy.serialize_for_reading(twin.rPr) == \
                docx.oxml.xmlchemy.serialize_for_reading(base.styles[name].element.rPr)


def test_the_settings_zoom_has_its_percent(base):
    assert base.settings.element.find(qn("w:zoom")).get(qn("w:percent")) == "100"


def test_the_properties_do_not_name_the_library(base):
    assert "python-docx" not in base.core_properties.author + base.core_properties.comments
    assert base.core_properties.created.year > 2013


def test_a_paragraph_in_each_style_comes_back(base):
    for name in STYLES:
        base.add_paragraph(f"In {name}", style=name)
    data = saved(base)
    package_check.check(data)
    again = docx.Document(io.BytesIO(data))
    assert [(p.style.name, p.text) for p in again.paragraphs] == [(n, f"In {n}") for n in STYLES]
