# casa-plugin-docx

Lets an agent of Casa build, read and change Word files (.docx) with tools. It writes paragraphs, numbered clauses at any level, tables, headers and footers with page numbers, on a base file's look or a plain one; it reads a file back with the number Word prints in front of every paragraph; and it edits a file in place, saying what an edit dropped or renumbered.

The plugin is generic: it knows nothing of what a text means. It needs no setup: no credentials, no sign-in, no network.

## Prerequisites

- **Casa 0.372.0 or later**, for the result contract in the manifest and the delivery of a file into the chat. Built and tested against 0.400.3.
- **An `amd64` Home Assistant host.** `server/vendor/` holds compiled modules for CPython 3.11 on linux x86_64 only, so on `aarch64` the plugin's server cannot start.

## Install

Ask the assistant, for example: *"Install the Word plugin from bonzanni/casa-plugin-docx for the assistant."* The configurator installs the latest release and assigns it. Any agent can have it; assign it with the `read` profile to an agent that should open and pass on Word files but not change them.

## Tools

| Tool | Description |
|---|---|
| `new_docx` | Make a document from a list of blocks, with lists, header, footer and page, on a base file or the plain look. Returns its id and its reading |
| `open_docx` | Open a .docx from Casa's handoff folder. Returns its id, what the file has, and its first items |
| `read_docx` | The current version as items (paragraphs and tables) with style, list, level and printed number, in pages; `contains` finds a phrase |
| `edit_docx` | Insert, replace, delete, re-level, replace words, set a cell, a header or a footer; one call makes one version. Returns the changed items and what was dropped, touched, moved or renumbered |
| `undo_docx_edit` | Drop the current version and go back to the one before |
| `export_docx` | Put the current version in the handoff folder for another plugin. Returns the path |
| `send_docx_to_chat` | Send the current version to the calling agent's own chat with the user (at most 20 MB) |
| `list_docx_documents` | List every working document, of every agent that uses the plugin: file name, when it was made and expires, versions. No ids |
| `erase_docx_documents` ⚠️ | Casa's `eraseTool`: deletes every working document, of every agent that uses the plugin |

⚠️ Protected: Casa asks the user to approve before it runs.

`send_docx_to_chat` is a `capability` tool in `casa.resultContract` (it delivers an `operator_file`, with its file name); every other tool is `safe`. The manifest declares one access profile, `read`: `open_docx`, `read_docx`, `export_docx` and `send_docx_to_chat`. An assignment without a profile gets every tool. How an agent uses the tools is in [`skills/docx/SKILL.md`](skills/docx/SKILL.md).

## The model

- A **working document** has an id and versions. The file that came in is version 0 and is never changed; every edit stores a whole new file as the next version.
- All agents that have the plugin share one store. An id is all it takes to read or change a document, so the listing shows what is stored without ids.
- A version number always means the same bytes: undo drops a version, and its number is not used again.
- The body is read as **items**, numbered `n` from 1: each paragraph and each table.
- An `n` holds for one version. An edit names the version it was read from and is refused when the document has moved on.
- In one call every `n` means the version that was read; if one edit is refused, none is made.
- A number is never text. A paragraph names a **list** and a **level**, and the plugin computes the number Word will print.
- An edit that loses something the text cannot show (a link, a field, formatting) says so. Comments and bookmarks are moved, never deleted.
- Before a version is stored it is checked: the package is sound, every style, list and reference exists, and the file opens and reads again. A file that fails is not stored.
- A file from outside is untrusted: it is checked for its kind, its size and its XML before anything reads it.
- A file opened and exported without an edit is the same file, byte for byte.

## Limits

- It never shows a page: nothing here lays out a Word file, so there is no page view, page count or PDF.
- Comments, tracked changes and footnotes are counted and kept, not shown or written (an edit can itself be made as a tracked change).
- Images, charts, text boxes, tables of contents, merged cells and sections are not created or changed; those in a file stay where an edit does not rewrite.
- Old .doc files, .docm, .dotx, .odt and files with a password are refused. A file is at most 25,000,000 bytes, and 20 MB for the chat.
- As tracked changes: inserting and deleting paragraphs, a new text for a paragraph, and `replace_text`. Tables, styles and list levels, cells, headers and footers are changed in a call without `track`.
- A document built on a base file leaves the base's body text, comments, notes, title and author names behind, and links and pictures only they used. What is part of its layout stays: headers and footers with their wording, note separators, custom XML parts, the company name in the file's properties.
- References to a clause number in a sentence are plain text and do not follow the numbering.
- Working documents are removed 7 days after they were made. Exported files stay in Casa's handoff folder for Casa's own 7 days; `erase_docx_documents` does not touch them, files in the chat, or Home Assistant backups.

## Uninstalling

When you uninstall the plugin, Casa asks what to do with its data:

- **Keep data**: the plugin is removed and its data folder stays.
- **Erase data**: `erase_docx_documents` deletes every working document.

## Env vars

| Variable | Set by | Description |
|---|---|---|
| `CLAUDE_PLUGIN_DATA` | Casa | The plugin's data folder; the working documents are in `documents/` |
| `CASA_HANDOFF_DIR` | Casa (default `/data/handoff`) | Casa's handoff folder: files come from here and are exported here |
| `CASA_PLUGIN_OUTBOX_DIR` | Casa (default `/data/plugin-outbox`) | Casa's plugin outbox: a file for the chat is staged here |

## Development

The tests run against the vendored libraries with CPython 3.11:

```bash
uv run --python 3.11 --with pytest==8.3.4 --no-project python -m pytest tests -q
python scripts/check_tracked_files.py
```

Tests build their documents in code. The second command fails if a Word file, PDF or image is tracked outside `server/vendor/`. CI runs both on every pull request and push to main.

Two things are checked on a development machine only:

- **Microsoft Word.** Tests with the marker `word` ask Word itself, from WSL through PowerShell (`tests/word/harness.py`), and skip where it is absent; leave them out with `-m "not word"`. The numbers Word printed for the numbering corpus are stored in `tests/golden/numbers.json`, so the numbering is tested everywhere; `tests/word/make_golden.py` asks Word again.
- **The Word schemas.** With `DOCX_SKILL_DIR` set to a folder that has `scripts/office/validate.py` (Anthropic's Word skill), produced files are also validated against the schemas.

### Vendored libraries

`server/vendor/` holds `mcp` 2.3.0, `python-docx` 1.2.0 and what they need, so the plugin runs without an install step. To rebuild it, from the repository's root:

```bash
uv pip install --target server/vendor --python-version 3.11 --python-platform x86_64-manylinux_2_28 --only-binary :all: -r server/requirements.txt
rm -rf server/vendor/bin
```

[`server/VENDORED.md`](server/VENDORED.md) lists the versions, and where the two modules copied from Casa come from.

## Licence

[MIT](LICENSE) for the plugin's own code. Each vendored package keeps its own licence, in its `*.dist-info/` folder.
