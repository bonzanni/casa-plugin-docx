"""The check every Word file from outside passes before anything else reads it.

A .docx is a ZIP of XML parts, and one made on purpose can cost a parser any amount of
memory, name files of this machine, or simply be something else. :func:`check` lets a
file through only when it is an ordinary Word document within fixed limits, and says in
one sentence what is wrong otherwise. It guarantees that python-docx never sees a part
that declares a DTD, that is not XML where XML is expected, or that is over the limits.

Every size is counted while unpacking, in small pieces; what the ZIP's directory claims
is only compared afterwards. A part counts as XML by its name or by its content type,
because python-docx decides by the content type. Nothing is unpacked to disk.
"""
from __future__ import annotations

import copy
import io
import posixpath
import zipfile
import zlib
from typing import NamedTuple

from lxml import etree

from refusal import Refused

MAX_BYTES = 25_000_000
MAX_ENTRIES = 2_000
MAX_UNPACKED = 150_000_000
MAX_XML_PART = 10_000_000
MAX_XML_TOTAL = 30_000_000
MAX_ELEMENTS = 400_000            # in one part
MAX_ELEMENTS_TOTAL = 1_000_000    # in all of them

CONTENT_TYPES = "[Content_Types].xml"
PACKAGE_RELS = "_rels/.rels"

_CHUNK = 64 * 1024
_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_ZIP = b"PK\x03\x04"
_DIRECTORY_RECORD = b"PK\x01\x02"
_ENCRYPTED = 0x41      # the ZIP flags of plain and of strong encryption
_DAMAGED = (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, OSError,
            RuntimeError, ValueError)
_DOCTYPES = [b"<!DOCTYPE"] + ["<!DOCTYPE".encode(e) for e in ("utf-16-le", "utf-16-be", "utf-32-le", "utf-32-be")]

_TYPES_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_RELS_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_MAIN_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
_STRICT_MAIN_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"
_WORD_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
_OTHER_MAINS = (       # part of the main part's content type, lower case -> what the file is
    ("ms-word.document.macroenabled", "a Word document with macros (.docm)"),
    ("ms-word.template", "a Word template with macros (.dotm)"),
    ("wordprocessingml.template", "a Word template (.dotx)"),
    ("spreadsheetml", "a spreadsheet"),
    ("ms-excel", "a spreadsheet"),
    ("presentationml", "a presentation"),
    ("ms-powerpoint", "a presentation"),
)

_SAVE_AS = "ask for it saved as a Word document (.docx)"


class ContentTypes(NamedTuple):
    """What ``[Content_Types].xml`` says; names and extensions in lower case."""
    overrides: dict[str, str]
    defaults: dict[str, str]

    def of(self, name: str) -> str | None:
        """The content type of the entry ``name``, or None when it has none."""
        name = name.lower()
        extension = posixpath.basename(name).rpartition(".")[2]
        return self.overrides.get("/" + name) or self.defaults.get(extension)


def check(data: bytes) -> None:
    """Raise :class:`Refused` unless ``data`` is a Word document within the limits."""
    _check_first_bytes(data)
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            _check_contents(zf)
    except _DAMAGED:
        raise Refused("The file is a ZIP archive that is damaged; ask for the file again.") from None
    _check_opens(data)


def xml_parser() -> etree.XMLParser:
    """A parser that resolves no entity, loads no DTD and never reaches the network."""
    return etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=False)


def read_content_types(xml: bytes) -> ContentTypes:
    root = etree.fromstring(xml, xml_parser())
    return ContentTypes(
        {el.get("PartName", "").lower(): el.get("ContentType", "") for el in root.findall(_TYPES_NS + "Override")},
        {el.get("Extension", "").lower(): el.get("ContentType", "") for el in root.findall(_TYPES_NS + "Default")})


def is_xml(name: str, content_type: str | None) -> bool:
    """Whether an entry is an XML part: by its name, or by the content type python-docx would go
    by. A picture in SVG is not one: nothing here parses it."""
    if name.lower().endswith((".xml", ".rels")):
        return True
    kind = (content_type or "").partition(";")[0].strip().lower()
    return kind.endswith(("+xml", "/xml")) and not kind.startswith("image/")


def _check_first_bytes(data: bytes) -> None:
    if len(data) > MAX_BYTES:
        raise Refused(f"The file is larger than {MAX_BYTES:,} bytes, the most this plugin takes.")
    if data.startswith(_OLE):
        raise Refused(f"The file is an old Word file (.doc) or a Word file protected by a password; {_SAVE_AS} "
                      "without a password.")
    if data.startswith(b"%PDF"):
        raise Refused("The file is a PDF, not a Word file.")
    if not data.startswith(_ZIP):
        raise Refused(f"The file is not a Word file (.docx); {_SAVE_AS}.")
    # zipfile reads the whole directory into objects when it opens the file, so a directory far over
    # the limit is refused first. A Word file inside this one brings records of its own: hence the room.
    if data.count(_DIRECTORY_RECORD) > 10 * MAX_ENTRIES:
        raise Refused(_too_many_entries())


def _too_many_entries() -> str:
    return f"The file holds more than {MAX_ENTRIES:,} parts, more than this plugin takes."


def _check_contents(zf: zipfile.ZipFile) -> None:
    entries = _check_directory(zf.infolist())
    if CONTENT_TYPES not in entries:
        if "mimetype" in entries:
            raise Refused(f"The file is an OpenDocument file (such as .odt), not a Word file; {_SAVE_AS}.")
        raise Refused(f"The file is a ZIP archive but not a Word file: it has no {CONTENT_TYPES}.")
    unpacked = {"all": 0, "xml": 0, "elements": 0}
    types = read_content_types(_check_xml(zf, entries.pop(CONTENT_TYPES), unpacked))
    rels = entries.pop(PACKAGE_RELS, None)
    _check_main_part(types, None if rels is None else _check_xml(zf, rels, unpacked))
    for name, info in entries.items():
        if is_xml(name, types.of(name)) and not info.is_dir():
            _check_xml(zf, info, unpacked)
        else:
            _unpack(zf, info, unpacked)


def _check_directory(infos: list[zipfile.ZipInfo]) -> dict[str, zipfile.ZipInfo]:
    if len(infos) > MAX_ENTRIES:
        raise Refused(_too_many_entries())
    entries: dict[str, zipfile.ZipInfo] = {}
    seen: set[str] = set()
    for info in infos:
        name = info.filename
        if not info.is_dir() and ("\\" in name or not {"", ".."}.isdisjoint(name.split("/"))):
            raise Refused(f"The file holds an entry with a name no Word file has ({name}); {_SAVE_AS} by Word.")
        if name.lower() in seen:       # part names differ by more than case
            raise Refused(f"The file is damaged: it holds the part {name} twice.")
        if info.flag_bits & _ENCRYPTED:
            raise Refused(f"The file is encrypted (its part {name} needs a password); ask for a copy without one.")
        # The two methods the format allows. The others also unpack without a bound on the piece returned.
        if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise Refused(f"The part {name} of the file is compressed in a way Word files do not use; {_SAVE_AS} "
                          "by Word.")
        seen.add(name.lower())
        entries[name] = info
    return entries


def _check_main_part(types: ContentTypes, rels: bytes | None) -> None:
    """Refuse the package, by name where it has one, unless its main part is a Word document."""
    for rel in [] if rels is None else etree.fromstring(rels, xml_parser()).findall(_RELS_NS + "Relationship"):
        if rel.get("Type") == _STRICT_MAIN_REL:
            raise Refused("The file is saved as Strict Open XML, which this plugin does not read; "
                          "ask for it saved as an ordinary Word document (.docx).")
        if rel.get("Type") == _MAIN_REL:
            kind = types.of(posixpath.normpath(rel.get("Target", "").lstrip("/"))) or ""
            if kind == _WORD_MAIN:
                return
            for part, what in _OTHER_MAINS:
                if part in kind.lower():
                    raise Refused(f"The file is {what}, not a Word document; {_SAVE_AS}.")
            break
    raise Refused("The file is an archive of the Office kind, but its main part is not a Word document.")


def _unpack(zf: zipfile.ZipFile, info: zipfile.ZipInfo, unpacked: dict[str, int], xml: bool = False) -> bytes:
    """Unpack one entry, adding to the counts as it goes; returns its bytes when it is XML."""
    # zipfile stops reading at the size the directory claims, so it is given one no entry may reach.
    real = copy.copy(info)
    real.file_size = MAX_UNPACKED + 1
    size, chunks = 0, []
    with zf.open(real) as entry:
        while chunk := entry.read(_CHUNK):
            size += len(chunk)
            unpacked["all"] += len(chunk)
            if unpacked["all"] > MAX_UNPACKED:
                raise Refused(f"The file unpacks to more than {MAX_UNPACKED:,} bytes, more than this plugin takes.")
            if xml:
                unpacked["xml"] += len(chunk)
                if size > MAX_XML_PART:
                    raise Refused(f"The part {info.filename} of the file unpacks to more than {MAX_XML_PART:,} "
                                  "bytes of XML, more than this plugin takes.")
                if unpacked["xml"] > MAX_XML_TOTAL:
                    raise Refused(f"The XML of the file unpacks to more than {MAX_XML_TOTAL:,} bytes, more than "
                                  "this plugin takes.")
                chunks.append(chunk)
    if size != info.file_size:
        raise zipfile.BadZipFile("the directory gives another size")
    return b"".join(chunks)


def _check_xml(zf: zipfile.ZipFile, info: zipfile.ZipInfo, unpacked: dict[str, int]) -> bytes:
    """Unpack an XML part and refuse a DTD, bad XML or too many elements; returns its bytes."""
    name, data = info.filename, _unpack(zf, info, unpacked, xml=True)
    doctype = f"The part {name} of the file declares a DOCTYPE, which no Word file has; the file was not opened."
    if any(mark in data for mark in _DOCTYPES):
        raise Refused(doctype)
    count = 0
    try:
        for _, el in etree.iterparse(io.BytesIO(data), events=("start",), resolve_entities=False, no_network=True,
                                     huge_tree=False, load_dtd=False):
            if not count and el.getroottree().docinfo.internalDTD is not None:    # in an encoding not looked for above
                raise Refused(doctype)
            count += 1
            if count > MAX_ELEMENTS:
                raise Refused(f"The part {name} of the file holds more than {MAX_ELEMENTS:,} XML elements, more "
                              "than this plugin takes.")
            unpacked["elements"] += 1
            if unpacked["elements"] > MAX_ELEMENTS_TOTAL:
                raise Refused(f"The file holds more XML elements in total than this plugin reads (at most "
                              f"{MAX_ELEMENTS_TOTAL:,}).")
            parent = el.getparent()
            while parent is not None and el.getprevious() is not None:     # what is already counted
                del parent[0]
    except etree.XMLSyntaxError:
        raise Refused(f"The file is damaged: its part {name} is not well-formed XML.") from None
    return data


def _check_opens(data: bytes) -> None:
    import docx      # only here: nothing above needs it, and nothing above may
    try:
        docx.Document(io.BytesIO(data))
    except Exception:
        raise Refused("The file looks like a Word document but cannot be opened; ask for it saved again by "
                      "Word.") from None
