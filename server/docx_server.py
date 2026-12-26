"""The tool surface: what the assistant calls, and the only place the modules meet.

A tool is a thin function at the end of this file; the work is in the plain functions before them,
which take the store and plain arguments, return dicts and raise ``Refused`` or ``DeliveryFailed``.
Nothing is held between calls: each opens the current version's bytes, works on the document they
make, and stores new bytes.

Guarantees:

- A version is stored only after its bytes passed the output check, opened again and were read to the
  end, and only after the whole result was made from that reading. Storing is the last step, so a call
  that fails has changed nothing, and a result describes the bytes its version number names.
- A call that changes a document holds the store's lock from the read of the current version to the
  storing of the next: no other server process of the install can come between.
- An edit is made on the version the assistant read, or refused.

``send_docx_to_chat`` is a capability tool in Casa's result contract: its result is JSON with the broker's
reference under ``file``, which Casa replaces with a receipt.
"""
from __future__ import annotations

import contextlib
import functools
import inspect
import io
import json
import os
import shutil
from typing import Annotated

import docx
from mcp.server.mcpserver import Context, MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from pydantic import ConfigDict, Field

import build
import casa_broker
import casa_handoff
import delivery
import edits as edits_mod
import headers
import intake
import package_check
import reading
from documents import MAX_BYTES, Store, docx_name
from refusal import Refused

RESULT_CHARS = 24_000       # of items in one result, as in a page of the reading


def _store() -> Store:
    root = os.environ.get("CLAUDE_PLUGIN_DATA")
    if not root:
        raise Refused("CLAUDE_PLUGIN_DATA is not set; the plugin has nowhere to keep its documents.")
    return Store(root)


# ---------------------------------------------------------------- shared steps

def _opened(data: bytes):
    return docx.Document(io.BytesIO(data))


def _checked(document, baseline: bytes | None, failure: str):
    """The bytes to store for ``document``, the document they open as and its items. ``failure`` is the
    refusal's sentence frame, with ``{}`` for what went wrong."""
    try:
        build.drop_unused_links(document)       # an edit leaves the address of a link it removed behind
        out = io.BytesIO()
        document.save(out)
        data = out.getvalue()
        package_check.check(data, baseline=baseline)
        reopened = _opened(data)
        return data, reopened, reading.items(reopened)
    except package_check.CheckFailed as exc:
        what = exc.what.rstrip(".")
    except Exception as exc:
        what = f"the new file could not be read back ({type(exc).__name__})"
    raise Refused(failure.format(what))


def _require_version(doc, version: int | None, otherwise: str) -> None:
    if version is not None and version != doc.version:
        raise Refused(f"The document is at version {doc.version}, not {version}: {otherwise}")


def _texts_and_numbers(item: dict) -> tuple[list, list]:
    """The texts and the numbers of an item's paragraphs, those in its cells included."""
    pairs = list(_paragraphs(item))
    return [text for text, _ in pairs], [number for _, number in pairs]


def _paragraphs(part):
    if isinstance(part, list):
        for member in part:
            yield from _paragraphs(member)
    elif isinstance(part, str):
        yield part, None
    elif "text" in part:
        yield part["text"], part.get("number")
    else:
        yield from _paragraphs(part.get("rows") or part.get("content") or part.get("type", ""))


def _renumbered(before: list[dict], after: list[dict], changed: set[int]) -> str | None:
    """Which items the call did not write now print another number: "items 14 to 37". Items are paired by
    their text, forward only, so this is a hint to read on and not a guarantee."""
    old = [_texts_and_numbers(item) for item in before]
    at, moved = 0, []
    for item in after:
        if item["n"] in changed:
            continue
        texts, numbers = _texts_and_numbers(item)
        partner = next((k for k in range(at, len(old)) if old[k][0] == texts), None)
        if partner is None:
            continue
        at = partner + 1
        if old[partner][1] != numbers:
            moved.append(item["n"])
    return f"items {moved[0]} to {moved[-1]}" if moved else None


def _within_size(items: list[dict]) -> tuple[list[dict], int | None]:
    """The items one result can carry, at least one, and the ``n`` of the first left out."""
    size = 0
    for k, item in enumerate(items):
        size += len(json.dumps(item, ensure_ascii=False))
        if k and size > RESULT_CHARS:
            return items[:k], item["n"]
    return items, None


# ---------------------------------------------------------------- the work of each tool

def _base_bytes(path: str) -> bytes:
    try:
        _, data = casa_handoff.capture(path)
    except casa_handoff.HandoffError as exc:
        if exc.kind == "file_too_large":
            raise Refused(f"The base file is larger than {MAX_BYTES:,} bytes, the most this plugin takes.") from None
        raise Refused(f"base_path is not a file in the handoff folder ({exc}).") from None
    intake.check(data)
    return package_check.strip_directory_entries(data)


def new(store: Store, filename: str, blocks: list, *, base_path: str | None = None, lists: dict | None = None,
        header=None, footer=None, page: dict | None = None) -> dict:
    with store.locked():
        base = _base_bytes(base_path) if base_path else None
        try:
            document = build.new_document(base, page)
            define = build.Lists(document, lists)
            build.append(document, build.make(document, [{"text": ""}] if blocks == [] else blocks, define, []))
            dropped = []
            for which, value in (("header", header), ("footer", footer)):
                if value is not None:
                    dropped += headers.set_from_argument(document, which, value)
            data, reopened, items = _checked(document, base, "The document was not made: {}. Nothing was stored.")
            result = reading.read(reopened, doc_id="", filename=docx_name(filename), version=0)
        except Refused:
            raise
        except Exception as exc:
            if base is None:
                raise
            # intake let the base through, but its structure is one the builder or the reading cannot work on
            raise Refused(f"This plugin cannot build on this base file: its structure could not be read "
                          f"({type(exc).__name__}). Ask for it saved again by Word, or build without a base. "
                          "Nothing was stored.") from None
        result["check"] = f"opens again; {len(items)} items"
        if dropped:
            result["dropped"] = dropped
        doc = store.create(filename, data)
    result.update(doc_id=doc.id, filename=doc.filename, version=doc.version)
    return result


def open_file(store: Store, path: str) -> dict:
    with store.locked():
        doc = store.open(path)
        try:
            result = reading.read(_opened(store.latest_bytes(doc.id)), doc_id=doc.id, filename=doc.filename,
                                  version=doc.version)
        except Exception:
            shutil.rmtree(store._dir(doc.id))
            raise Refused("This plugin cannot read this file's structure, so it was not opened; ask for it saved "
                          "again by Word.") from None
    result["check"] = f"opened; {result['items_total']} items"
    return result


def read(store: Store, doc_id: str, start: int = 1, limit: int = 100, contains: str | None = None) -> dict:
    with store.locked():
        doc = store.get(doc_id)
        data = store.latest_bytes(doc_id)
    return reading.read(_opened(data), doc_id=doc.id, filename=doc.filename, version=doc.version, start=start,
                        limit=limit, contains=contains or None)


def edit(store: Store, doc_id: str, version: int, edits: list, lists: dict | None = None,
         track: dict | None = None) -> dict:
    with store.locked():
        doc = store.get(doc_id)
        _require_version(doc, version, "read it again (read_docx) and base the edits on what it shows.")
        if not isinstance(edits, list) or not edits:
            raise Refused("edits must be a list with at least one edit; nothing was changed.")
        base = store.latest_bytes(doc_id)
        document = _opened(base)
        before = reading.items(document)
        report = edits_mod.apply(document, edits, lists=lists, track=track)
        place = {element: n for n, element in enumerate(reading.item_elements(document), 1)}
        changed = {place[element] for element in report.pop("elements")}
        data, _, items = _checked(
            document, base, f"The change was not stored: {{}}. The document is unchanged at version {doc.version}.")
        shown, next_start = _within_size(reading.around(items, changed))
        result = {"doc_id": doc.id, "filename": doc.filename, "version": None,
                  "check": f"opens again; {len(items)} items", "items_total": len(items), "items": shown}
        if next_start is not None:
            result["next_start"] = next_start
        renumbered = _renumbered(before, items, changed)
        if renumbered:
            result["renumbered"] = renumbered
        result.update(report)
        result["version"] = store.add_version(doc_id, data)
    return result


def undo(store: Store, doc_id: str) -> dict:
    with store.locked():
        version = store.undo(doc_id)
        items = reading.item_elements(_opened(store.latest_bytes(doc_id)))
    return {"doc_id": doc_id, "version": version, "items_total": len(items)}


def _to_deliver(store: Store, doc_id: str, version: int | None, nothing: str):
    with store.locked():
        doc = store.get(doc_id)
        _require_version(doc, version, f"{nothing}. Read it again (read_docx) before you pass it on.")
        return doc, store.latest_bytes(doc_id)


def export(store: Store, doc_id: str, filename: str | None = None, version: int | None = None) -> dict:
    doc, data = _to_deliver(store, doc_id, version, "nothing was exported")
    return {**delivery.export(data, filename or doc.filename), "version": doc.version}


def send(store: Store, doc_id: str, caption: str = "", version: int | None = None) -> dict:
    doc, data = _to_deliver(store, doc_id, version, "nothing was sent")
    return {**delivery.send_to_chat(data, doc.filename, caption or ""), "version": doc.version}


def list_stored(store: Store) -> dict:
    documents, unreadable = store.list_documents()
    result = {"documents": documents, "total": len(documents)}
    if unreadable:
        result["unreadable"] = unreadable
    return result


def erase(store: Store) -> dict:
    """Casa's erase result: ``erasure`` is complete only when nothing is left."""
    removed, left = store.erase_documents()
    if removed:
        noun, its = ("document", "its") if removed == 1 else ("documents", "their")
        lines = [f"Deleted {removed} working {noun} and all {its} versions."]
    else:
        lines = ["No working document was deleted." if left else "There were no working documents."]
    if left:
        lines.append("Could not delete: " + ", ".join(f"documents/{name}" for name in left)
                     + "; run the erase again.")
    lines.append("Not the plugin's to remove: files already exported or sent. Those sent to a chat stay there, "
                 "those in Casa's handoff folder are removed by Casa after its 7-day retention, and Home "
                 "Assistant backups taken earlier still hold this data.")
    return {"erasure": "incomplete" if left else "complete", "report": " ".join(lines), "documents_removed": removed}


# ---------------------------------------------------------------- the tools

mcp = MCPServer("docx")


def _tool(fn):
    """Serve ``fn`` as a tool whose dict result is sent as JSON text.

    mcp 2.x runs a plain function on a worker thread; behind this coroutine it runs on the event loop's own,
    so one call ends before the next starts. The library also hides the text of any exception but a
    ``ToolError``, so a refusal is raised as one with its reason, and any other failure with its type alone:
    its text could hold words of the document. The call's ``Context`` comes in as ``ctx``, which the schema
    does not show; ``casa_broker.serving`` names that call in a deposit made while ``fn`` runs.
    """
    @functools.wraps(fn)
    async def call(ctx: Context, **kwargs):
        with casa_broker.serving(ctx):
            try:
                return json.dumps(fn(**kwargs), ensure_ascii=False)
            except (Refused, delivery.DeliveryFailed) as exc:
                raise ToolError(exc.reason) from None
            except Exception as exc:
                raise ToolError(f"The docx plugin failed on this call: {type(exc).__name__}. Nothing was "
                                "changed.") from exc

    signature = inspect.signature(fn, eval_str=True)
    call.__signature__ = signature.replace(return_annotation=str, parameters=[
        *signature.parameters.values(),
        inspect.Parameter("ctx", inspect.Parameter.KEYWORD_ONLY, annotation=Context)])
    call.__annotations__ = {**{p.name: p.annotation for p in signature.parameters.values()}, "ctx": Context,
                            "return": str}
    mcp.tool(structured_output=False)(call)
    _refuse_undeclared(mcp._tool_manager.get_tool(fn.__name__))
    return fn


def _refuse_undeclared(tool) -> None:
    """Make the registered ``tool`` refuse an argument it does not declare, and say so in its schema. The
    library ignores such an argument and has no setting for it, so the argument model it reads on every
    call is replaced by a strict subclass."""
    model = tool.fn_metadata.arg_model
    strict = type(model.__name__, (model,), {"model_config": ConfigDict(extra="forbid")})
    tool.fn_metadata.arg_model = strict
    tool.parameters = strict.model_json_schema(by_alias=True)


DocId = Annotated[str, Field(description="The document's id, from new_docx or open_docx.")]
CurrentVersion = Annotated[int | None, Field(
    description="The version you mean; refused when the document is at another. Left out: the current one.")]
NewLists = Annotated[dict[str, list[str]] | None, Field(description=(
    'Lists to define: a name, and per level its first number as it prints, as in {"clauses": ["1", "1.1", '
    '"(a)", "(i)"]}. "bullets" and "numbers" exist without this.'))]


@_tool
def new_docx(
        filename: Annotated[str, Field(description="The document's file name; .docx is added when missing.")],
        blocks: Annotated[list[dict], Field(description="The document's content, in order. May be empty.")],
        base_path: Annotated[str, Field(description=(
            "A .docx in the handoff folder whose styles, lists, page, header and footer the new document takes; "
            "its text is not taken. Left out: a plain A4 look in Arial."))] = "",
        lists: NewLists = None,
        header: Annotated[str | dict[str, str] | None, Field(description=(
            'Header text for every page, or {"first": text, "other": text}. Left out: as in the base.'))] = None,
        footer: Annotated[str | dict[str, str] | None, Field(description=(
            'As header, for the footer, as in "Page <page/> of <pages/>".'))] = None,
        page: Annotated[dict | None, Field(description=(
            'Only without base_path: {"size": "A4" or "Letter", "orientation": "portrait" or "landscape", '
            '"margins_mm": {"top": 25, "bottom": 25, "left": 25, "right": 25}}, each optional.'))] = None) -> dict:
    """Make a Word document from blocks. Returns its doc_id and the first page of its reading: check the
    numbers and texts there, you cannot see the pages. A number is never typed into the text: use list and level.
    Blocks: {"text", "style", "list", "level", "restart", "align", "keep_with_next", "page_break_before"},
    {"type": "table", "rows": [[...]], ...}, {"type": "page_break"}; text takes <b> <i> <u> <mark> <br/>. The
    docx skill has them in full."""
    return new(_store(), filename, blocks, base_path=base_path, lists=lists, header=header, footer=footer, page=page)


@_tool
def open_docx(path: Annotated[str, Field(description="The file's path in Casa's handoff folder.")]) -> dict:
    """Open a Word file (.docx) from the handoff folder to read, change or pass it on. Returns its doc_id, what
    the file has (styles, lists, header, footer, comments and tracked changes) and its first items, each with
    the number Word prints (number_approx: true where it may print another). The file itself is never changed:
    the plugin works on a copy."""
    return open_file(_store(), path)


@_tool
def read_docx(
        doc_id: DocId,
        start: Annotated[int, Field(description="The item to start from.")] = 1,
        limit: Annotated[int, Field(description="At most this many items, 1 to 500.")] = 100,
        contains: Annotated[str, Field(description=(
            "Only items whose text holds this phrase (case matters, no marks), as in clause 4.2."))] = "") -> dict:
    """Read the current version: its paragraphs and tables as items with n, text, style, list, level and the
    number Word prints (an item with number_approx: true may print another one). Long documents come in pages: go on with start = next_start until it is null. Use the
    n and the version it returns in edit_docx; an n holds for that version only."""
    return read(_store(), doc_id, start, limit, contains)


@_tool
def edit_docx(
        doc_id: DocId,
        version: Annotated[int, Field(description="The version the n in edits were read from; it must be the current one.")],
        edits: Annotated[list[dict], Field(description="One or more edits; all are made, or none.")],
        lists: NewLists = None,
        track: Annotated[dict | None, Field(description=(
            'Make the edits as tracked changes by this author, as in {"author": "A. Example"}. Left out: '
            "plain edits."))] = None) -> dict:
    """Change the document, making one new version. Every n means the item of the version you read, whatever
    the other edits of the call do. Returns the changed items with two either side, and what to look at:
    dropped, touched_marks, anchors_moved, renumbered.
    Edits by op: insert (after, before or at, blocks), replace (n, text or block), delete (n, to), set (n, style,
    list, level, restart, align, ...), replace_text (find, with, n, all), set_cell (n, row, col, text or blocks),
    set_header and set_footer (text, pages). The docx skill has an example of each."""
    return edit(_store(), doc_id, version, edits, lists, track)


@_tool
def undo_docx_edit(doc_id: DocId) -> dict:
    """Drop the current version and go back to the one before. Returns the version now current; read it again
    before the next edit. The dropped version cannot be brought back and its number is not used again."""
    return undo(_store(), doc_id)


@_tool
def export_docx(
        doc_id: DocId,
        filename: Annotated[str, Field(description="Another file name for the copy. Left out: the document's own.")] = "",
        version: CurrentVersion = None) -> dict:
    """Put the current version in Casa's handoff folder for another plugin (to attach to an email, to upload).
    Returns handoff_path. The user does not see this file: use send_docx_to_chat for that."""
    return export(_store(), doc_id, filename, version)


@_tool
def send_docx_to_chat(
        doc_id: DocId,
        caption: Annotated[str, Field(description="One short line under the file.")] = "",
        version: CurrentVersion = None) -> dict:
    """Send the current version as a Word file, at most 20 MB, to your own chat with the user, which is not the
    chat the user wrote in when another agent handed you the work. Returns the version sent and handoff_path, the
    same file for another plugin."""
    return send(_store(), doc_id, caption, version)


@_tool
def list_docx_documents() -> dict:
    """List every working document of this plugin, of every agent that uses it, newest first: what
    erase_docx_documents would delete. Each has its filename, when it was created and when it expires (UTC), its
    current version and how many versions are kept. unreadable, when there, counts damaged or stray entries the
    erase deletes too. It gives no ids: a document is reached with the id its own new_docx or open_docx returned."""
    return list_stored(_store())


@_tool
def erase_docx_documents() -> dict:
    """Delete every working document of this plugin and all versions, those of every agent that uses it; needs the
    user's approval. Call list_docx_documents first and tell the user what will be deleted before you ask. Files
    already exported or sent stay. Returns Casa's erase result: erasure complete or incomplete, and a report."""
    return erase(_store())


if __name__ == "__main__":
    with contextlib.suppress(Refused, OSError):     # an old document left behind must not keep the server down
        _store().purge_old()
    mcp.run()
