import io
import struct
import zipfile

import pytest

import default_base
import intake
from fixtures import marked_docx, parts_of, rezip, simple_docx, zip_with
from processes import check_intake, child
from refusal import Refused

MAIN = "word/document.xml"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def refusal_of(data: bytes) -> str:
    with pytest.raises(Refused) as e:
        intake.check(data)
    return e.value.reason


def with_main_type(content_type: str) -> bytes:
    data = simple_docx()
    types = parts_of(data)["[Content_Types].xml"].replace(
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", content_type.encode())
    return rezip(data, {"[Content_Types].xml": types})


def with_part(xml: bytes, name: str = "customXml/item9.xml") -> bytes:
    return rezip(simple_docx(), {name: xml})


def patched_central(data: bytes, name: str, offset: int, value: bytes) -> bytes:
    """``data`` with ``value`` written ``offset`` bytes into the central directory's record of ``name``."""
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        at = zf.start_dir
        for info in zf.infolist():
            if info.filename == name:
                break
            at = data.index(b"PK\x01\x02", at + 4)
    assert data[at:at + 4] == b"PK\x01\x02" and data[at + 46:at + 46 + len(name)] == name.encode()
    return data[:at + offset] + value + data[at + offset + len(value):]


# -- what passes ------------------------------------------------------------

@pytest.mark.parametrize("make", [simple_docx, marked_docx, default_base.build])
def test_a_word_file_passes(make):
    intake.check(make())


def test_an_svg_picture_with_a_doctype_is_not_an_xml_part():
    data = simple_docx()
    types = parts_of(data)["[Content_Types].xml"].replace(
        b"</Types>", b'<Default Extension="svg" ContentType="image/svg+xml"/></Types>')
    intake.check(rezip(data, {"[Content_Types].xml": types,
                              "word/media/a.svg": b'<!DOCTYPE svg><svg xmlns="http://www.w3.org/2000/svg"/>'}))


# -- not a Word file --------------------------------------------------------

@pytest.mark.parametrize("data, words", [
    (b"PK\x03\x04" + b"0" * 25_000_000, ["25,000,000 bytes"]),
    (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 512, ["old Word file (.doc)", "password"]),
    (b"%PDF-1.7\n%%EOF", ["PDF"]),
    (b"\x07\x91 random bytes", ["not a Word file"]),
    (b"", ["not a Word file"]),
    (b"PK\x03\x04 and then nothing", ["damaged"]),
    (zip_with({"a.txt": b"x"}), ["ZIP", "[Content_Types].xml"]),
    (zip_with({"mimetype": b"application/vnd.oasis.opendocument.text", "content.xml": b"<a/>"}), ["OpenDocument"]),
    (with_main_type("application/vnd.ms-word.document.macroEnabled.main+xml"), [".docm"]),
    (with_main_type("application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"), [".dotx"]),
    (with_main_type("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"), ["spreadsheet"]),
    (with_main_type("application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"),
     ["presentation"]),
    (with_main_type("application/vnd.example.other+xml"), ["not a Word document"]),
    (rezip(simple_docx(), {"_rels/.rels": None}), ["not a Word document"]),
], ids=["large", "ole", "pdf", "random", "empty", "cut", "zip", "odt", "docm", "dotx", "xlsx", "pptx", "other", "norels"])
def test_a_file_of_another_kind_is_named(data, words):
    reason = refusal_of(data)
    assert all(word in reason for word in words), reason


def test_a_strict_open_xml_file_is_named():
    data = simple_docx()
    rels = parts_of(data)["_rels/.rels"].replace(
        b"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        b"http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument")
    assert "Strict" in refusal_of(rezip(data, {"_rels/.rels": rels}))


# -- the ZIP ----------------------------------------------------------------

def test_too_many_entries():
    assert "2,000" in refusal_of(rezip(simple_docx(), {f"x/{i}.bin": b"" for i in range(2000)}))


def test_a_directory_of_very_many_entries_is_refused_before_it_is_read(monkeypatch):
    monkeypatch.setattr(zipfile, "ZipFile", lambda *a, **k: pytest.fail("the directory was read"))
    assert "2,000" in refusal_of(b"PK\x03\x04" + (b"PK\x01\x02" + b"\0" * 43) * 100_000)


@pytest.mark.parametrize("twin", [MAIN, "Word/Document.xml"])
def test_a_repeated_entry_name(twin):
    out = io.BytesIO(simple_docx())
    with zipfile.ZipFile(out, "a") as zf, pytest.warns(UserWarning) if twin == MAIN else open("/dev/null"):
        zf.writestr(twin, b"<a/>")
    reason = refusal_of(out.getvalue())
    assert "twice" in reason and twin in reason


@pytest.mark.parametrize("name", ["/word/x.bin", "word\\x.bin", "word//x.bin", "../x.bin", "word/../x.bin", "word/.."])
def test_an_entry_name_no_word_file_has(name):
    assert "holds an entry with a name no Word file has" in refusal_of(rezip(simple_docx(), {name: b"x"}))


def test_directory_entries_and_dots_within_a_name_pass():
    intake.check(rezip(simple_docx(), {"word/": b"", "word/a..b.bin": b"x"}))


def test_an_encrypted_entry():
    assert "encrypted" in refusal_of(patched_central(simple_docx(), MAIN, 8, struct.pack("<H", 1)))


def test_an_entry_compressed_in_another_way():
    out = io.BytesIO(simple_docx())
    with zipfile.ZipFile(out, "a") as zf:
        zf.writestr("x.bin", b"0" * 1000, zipfile.ZIP_BZIP2)
    assert "compressed" in refusal_of(out.getvalue())


def test_an_entry_whose_bytes_are_damaged():
    assert "damaged" in refusal_of(patched_central(simple_docx(), MAIN, 16, b"\1\2\3\4"))


# -- sizes, counted while unpacking -----------------------------------------

BIG_XML = b"<a>" + b" " * 10_000_000 + b"</a>"


def test_an_xml_part_over_its_limit():
    reason = refusal_of(with_part(BIG_XML))
    assert "customXml/item9.xml" in reason and "10,000,000" in reason


def test_an_xml_part_over_its_limit_that_claims_to_be_small():
    data = patched_central(with_part(BIG_XML), "customXml/item9.xml", 24, struct.pack("<I", 100))
    assert "10,000,000" in refusal_of(data)


def test_an_entry_that_claims_another_size():
    data = patched_central(simple_docx(), MAIN, 24, struct.pack("<I", 100))
    assert "damaged" in refusal_of(data)


def test_all_xml_parts_together_over_their_limit():
    part = b"<a>" + b" " * 9_900_000 + b"</a>"
    reason = refusal_of(rezip(simple_docx(), {f"customXml/item{i}.xml": part for i in range(10, 14)}))
    assert "30,000,000" in reason


def test_everything_together_over_its_limit():
    reason = refusal_of(rezip(simple_docx(), {f"word/media/{i}.bin": b"\0" * 50_000_000 for i in range(3)}))
    assert "150,000,000" in reason


# -- XML --------------------------------------------------------------------

def test_a_part_with_a_doctype():
    reason = refusal_of(with_part(b"<!DOCTYPE a><a/>"))
    assert "DOCTYPE" in reason and "customXml/item9.xml" in reason


@pytest.mark.parametrize("encoding, codec, start", [
    ("UTF-16", "utf-16-le", b"\xff\xfe"), ("UTF-16", "utf-16-be", b"\xfe\xff"), ("UTF-7", "ascii", b"")])
def test_a_doctype_in_another_encoding(encoding, codec, start):
    text = f'<?xml version="1.0" encoding="{encoding}"?><!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>'
    if encoding == "UTF-7":
        text = text.replace("<!", "+ADwAIQ-")
    data = start + text.encode(codec)
    assert b"<!DOCTYPE" not in data
    assert "DOCTYPE" in refusal_of(with_part(data))


def test_an_external_entity_is_refused_for_its_doctype_and_never_read(tmp_path):
    secret = tmp_path / "secret.txt"
    secret.write_text("quarrow-secret")
    main = (f'<!DOCTYPE w:document [<!ENTITY s SYSTEM "file://{secret}">]><w:document {W}><w:body><w:p><w:r>'
            '<w:t>&s;</w:t></w:r></w:p><w:sectPr/></w:body></w:document>').encode()
    reason = refusal_of(rezip(simple_docx(), {MAIN: main}))
    assert "DOCTYPE" in reason and "quarrow-secret" not in reason


def test_billion_laughs_is_refused_fast_and_in_little_memory():
    lines = ['<!ENTITY l0 "lol">'] + [f'<!ENTITY l{i} "{f"&l{i - 1};" * 10}">' for i in range(1, 10)]
    data = with_part(f'<!DOCTYPE a [{"".join(lines)}]><a>&l9;</a>'.encode())
    with child(check_intake, data) as c:
        reason, peak, seconds = c.told()
    assert "DOCTYPE" in reason and peak < 100_000_000 and seconds < 1


def test_too_many_elements_in_one_part():
    intake.check(with_part(b"<a>" + b"<b/>" * 399_999 + b"</a>"))
    reason = refusal_of(with_part(b"<a>" + b"<b/>" * 400_000 + b"</a>"))
    assert "400,000" in reason and "customXml/item9.xml" in reason


def test_a_part_that_is_not_well_formed():
    reason = refusal_of(with_part(b"<a><b></a>"))
    assert "customXml/item9.xml" in reason and "XML" in reason


def test_a_part_that_is_xml_by_its_content_type_only_is_checked_as_xml():
    data = simple_docx()
    parts = parts_of(data)
    doc = b"<!DOCTYPE a>" + parts[MAIN].split(b"?>", 1)[1]
    reason = refusal_of(rezip(data, {
        MAIN: None, "word/document.bin": doc,
        "_rels/.rels": parts["_rels/.rels"].replace(b"word/document.xml", b"word/document.bin"),
        "[Content_Types].xml": parts["[Content_Types].xml"].replace(b"/word/document.xml", b"/word/document.bin")}))
    assert "DOCTYPE" in reason and "word/document.bin" in reason


def test_a_package_python_docx_cannot_open():
    assert "cannot be opened" in refusal_of(rezip(simple_docx(), {"word/styles.xml": None}))


def with_headers(main: bytes | None, headers: list[bytes]) -> bytes:
    """A document with these header parts, all related to the main part so that python-docx parses them."""
    data = simple_docx()
    parts = parts_of(data)
    rels, types = "word/_rels/document.xml.rels", "[Content_Types].xml"
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    links = "".join(f'<Relationship Id="h{i}" Type="{office}/header" Target="header{i}.xml"/>'
                    for i in range(len(headers)))
    kinds = "".join(f'<Override PartName="/word/header{i}.xml" ContentType="application/vnd.openxmlformats-'
                    'officedocument.wordprocessingml.header+xml"/>' for i in range(len(headers)))
    return rezip(data, {
        MAIN: main or parts[MAIN],
        rels: parts[rels].replace(b"</Relationships>", links.encode() + b"</Relationships>"),
        types: parts[types].replace(b"</Types>", kinds.encode() + b"</Types>"),
        **{f"word/header{i}.xml": header for i, header in enumerate(headers)}})


def test_too_many_elements_in_all_parts_together():
    header = f"<w:hdr {W}>".encode() + b"<w:p/>" * 399_990 + b"</w:hdr>"
    intake.check(with_headers(None, [header] * 2))
    tiny = b'<hdr xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + b"<p/>" * 399_990 + b"</hdr>"
    for data in (with_headers(None, [header] * 3), with_headers(None, [tiny] * 18)):
        reason = refusal_of(data)
        assert "1,000,000" in reason and "more XML elements in total than this plugin reads" in reason


def filled(tag: str, size: int, paragraphs: int, end: bytes = b"") -> bytes:
    """A part of about ``size`` bytes: paragraphs of two elements each, filled up with text."""
    text = b"x" * (size // paragraphs - len("<w:p><w:t></w:t></w:p>"))
    return f"<w:{tag} {W}>".encode() + (b"<w:p><w:t>" + text + b"</w:t></w:p>") * paragraphs + end + f"</w:{tag}>".encode()


def test_the_largest_file_the_limits_allow_stays_bounded():
    main = filled("body", 9_900_000, 199_990, b"<w:sectPr/>")
    main = f"<w:document {W}>".encode() + main + b"</w:document>"
    data = with_headers(main, [filled("hdr", 9_900_000, 199_990), filled("hdr", 9_500_000, 90_000)])
    xml = [part for name, part in parts_of(data).items() if name.endswith((".xml", ".rels"))]
    assert 29_500_000 < sum(map(len, xml)) <= 30_000_000 and 970_000 < sum(part.count(b"<w:") for part in xml)
    with child(check_intake, data) as c:
        reason, peak, seconds = c.told()
    assert reason is None and peak < 800_000_000 and seconds < 30
