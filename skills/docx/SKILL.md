---
name: docx
description: Use when the user wants a Word file (.docx) made, read, checked, changed or passed on, such as a letter, an agreement, a report or a form in Word, with numbered clauses, tables, headers and footers, page numbers or tracked changes.
---

# Word documents

These tools build, read and change Word files (.docx). They know nothing of what a text means: you decide the content, the structure and the wording.

## The flow

1. **Start.** `new_docx` builds a document from blocks. `open_docx` opens an existing file by its path in the handoff folder (`share_inbound_file` for a file the user sent in chat, another plugin's download tool for an attachment or a stored file). Both return a `doc_id` and the first page of the reading.
2. **Read.** `read_docx` lists the document as items, each with its `n`. Go on with `start` = `next_start` until it is null. Read all of a document before you change its structure.
3. **Edit.** `edit_docx` with the `version` you read and the `n` of that version. Each call makes one new version; `undo_docx_edit` drops the last one.
4. **Pass on.** `send_docx_to_chat` shows the file to the user, in your own chat with them. `export_docx` returns a `handoff_path` for another plugin (to attach to an email, to upload).

When another agent handed you the work, your chat is not the one the user wrote in: say in your answer which chat the file is in. If Casa refuses the send because you have no open chat of your own, it says why; then hand the file on with `export_docx`, or say that it was not sent.

A refusal says what was wrong and what to do, and nothing was changed: correct the call, do not repeat it unchanged.

**You never see a page.** The plugin cannot show how the document looks, how many pages it has or where they break. When layout matters, say so to the user and ask them to look at the file, or look at a converted copy with a plugin that can make one.

Documents are kept for 7 days. After that, open the file again.

## Stored documents

All agents that have this plugin share one store. `list_docx_documents` shows what is in it, without ids: you reach a document only with the `doc_id` you were given when it was made or opened.

`erase_docx_documents` deletes everything in the store. Before you call it, list the documents and tell the user what goes, including those you did not make and any `unreadable` entries.

## Blocks

A document is a list of blocks. A field or type that does not exist is refused.

**Paragraph** (the default type):

| Field | Meaning |
|---|---|
| `text` | The text, with marks (below). One paragraph per block; no newlines |
| `style` | A paragraph style of the file, by the name in `styles`: "Title", "Heading 1". Left out: the file's normal text |
| `list`, `level` | The list it is numbered in, and the level, 1 to 9 (default 1) |
| `restart` | `true`: the list starts again at its first number here |
| `align` | `left`, `center`, `right`, `justify` |
| `keep_with_next`, `page_break_before` | `true` |

**Table:** `{"type": "table", "rows": [["a", "b"], ["c", "d"]]}`. Every row has the same number of cells. A cell is a text, or a list of texts and paragraph blocks (one paragraph each). Optional: `borders` (default `true`), `widths_mm` (one per column), `keep_together` (`true`: the table stays on one page), `style` (a table style of the file). Two tables in a row need a paragraph between them, an empty one will do.

**Page break:** `{"type": "page_break"}`.

**Marks in a text:** `<b>…</b>`, `<i>…</i>`, `<u>…</u>`, `<mark>…</mark>` (yellow), `<br/>` (a new line in the same paragraph), a tab character, and the fields `<page/>` and `<pages/>` (page number and page count, for a header or footer). Marks nest and must close in order. Anything else is plain text, so `Fennick & Sons` and `a < b` are written as they stand; write `&lt;b&gt;` to show a mark itself.

## Lists

**Never type a number into a text.** Word prints it from the list and the level, and renumbers when something is inserted.

- Define a list in the argument `lists`: a name, and for each level its first number as it prints. `1`, `a`, `A`, `i` and `I` standing alone are the counters; everything else is printed as it is. `1.1` repeats the level above.
- `bullets` and `numbers` (1. / a. / i.) exist without being defined.
- A file you opened, or a base, has its own lists. The reading shows them under `lists`; use them by name. A list without a name of its own is called `list-` and a number.
- `level` without `list` joins the list of the nearest numbered paragraph before it.
- Naming a list goes on counting where that list left off, also after other text. `restart: true` starts it again; after a restart it cannot go back to the earlier count.
- A style can carry numbering itself: then the style alone numbers the paragraph.

## A complete example

`new_docx` with these arguments:

```json
{
  "filename": "services agreement.docx",
  "lists": {"recitals": ["(A)"], "clauses": ["1", "1.1", "(a)"]},
  "footer": "Page <page/> of <pages/>",
  "header": {"first": "", "other": "DRAFT"},
  "blocks": [
    {"text": "Services agreement", "style": "Title", "align": "center"},
    {"type": "table", "borders": false, "rows": [
      ["<b>Fennick Holding B.V.</b><br/>(the client)", "<b>Quarrow Trading B.V.</b><br/>(the adviser)"]]},
    {"text": "Background", "style": "Heading 2"},
    {"text": "Fennick wants advice on its warehouse.", "list": "recitals"},
    {"text": "Quarrow gives such advice.", "list": "recitals"},
    {"text": "Services", "style": "Heading 1", "list": "clauses", "level": 1},
    {"text": "Quarrow shall:", "list": "clauses", "level": 2, "keep_with_next": true},
    {"text": "visit the warehouse once a month; and", "level": 3},
    {"text": "report within ten days of each visit.", "level": 3},
    {"text": "Fee", "style": "Heading 1", "list": "clauses", "level": 1},
    {"text": "The fee is <b>EUR 1,000</b> per month.", "list": "clauses", "level": 2},
    {"text": "The fee is reviewed every year.", "list": "clauses", "level": 2},
    {"text": "Signed by the parties:", "keep_with_next": true},
    {"type": "table", "borders": false, "keep_together": true, "rows": [
      ["Fennick Holding B.V.", "Quarrow Trading B.V."],
      [["", "", "____________________"], ["", "", "____________________"]],
      ["Name:", "Name:"], ["Date:", "Date:"]]}
  ]
}
```

It reads back as 14 items: "Services" is item 6 with number `1`, "Quarrow shall:" item 7 with `1.1`, the two tasks `(a)` and `(b)`, "Fee" item 10 with `2`.

**On a base file:** `base_path` gives a file whose styles, lists, page, header and footer the new document takes; its body text, comments and footnotes are not taken, nor its title and the names of who wrote it. What belongs to its layout stays, the wording of headers and footers included. To see which style and list names it has, open it with `open_docx` first. Without a base, `page` sets size, orientation and margins; with one, the base sets the page.

## Header and footer

A text is for every page. `{"first": …, "other": …}` gives the first page its own; `even` can be given only when the file has separate even pages. A text replaces the first paragraph of the header or footer; anything below it stays. An empty text empties that paragraph.

## Reading

| In an item | Meaning |
|---|---|
| `n` | Its position, for `edit_docx`. It holds for this version only |
| `number` | The number Word prints in front of the text. It is not part of `text` |
| `number_approx` | `true`: Word may print another number here; do not rely on it |
| `restart` | The list starts again here |
| `has` | What the paragraph holds that `text` cannot show: `link`, `field`, `image`, `comment`, `change`, `footnote`, `page_break`, `formatting`, `other` |
| `change` | `inserted` or `deleted`: the whole paragraph is a tracked insertion or deletion |
| `joins_next` | This text joins the next paragraph once the deletion is accepted |
| `section_break` | The paragraph ends a section; it cannot be deleted |

- A field left out is at its default: no `style` means the file's normal text.
- **Tracked changes read as if accepted:** inserted text is there, deleted text is not.
- `marks` counts the comments, tracked changes and footnotes. Their own text is not shown. The count of tracked changes is of the marks in the file; Word shows neighbouring marks as one, so its number can be lower.
- A file exported from Google Docs brings its suggestions as tracked changes and its comments as comments; its lists have no names of their own, so they read as `list-1`, `list-2`.
- In a table a cell is a text, or a list when it holds more. `span` is a cell over several columns, `joined_above` one that belongs to the cell above.
- `contains` finds items by a phrase. It searches the text, not the numbers.

## Edits

All `n` in a call mean the version you read, whatever the other edits of the call do, so give related edits in one call. An item you delete or replace with a block takes no other edit in that call, except inserts beside it. If one edit is refused, none is made.

One edit of each kind, as they could be made together on the example above:

```json
[
  {"op": "insert", "after": 9, "blocks": [{"text": "answer questions by telephone.", "level": 3}]},
  {"op": "insert", "at": "end", "blocks": [{"text": "Annex: the warehouse", "style": "Heading 1", "page_break_before": true}]},
  {"op": "replace", "n": 11, "text": "The fee is <b>EUR 1,200</b> per month."},
  {"op": "replace", "n": 3, "block": {"text": "Recitals", "style": "Heading 2"}},
  {"op": "delete", "n": 12},
  {"op": "set", "n": 13, "align": "center"},
  {"op": "replace_text", "find": "warehouse", "with": "depot", "all": true},
  {"op": "set_cell", "n": 14, "row": 3, "col": 1, "text": "Name: A. Example"},
  {"op": "set_header", "text": "FINAL", "pages": "other"},
  {"op": "set_footer", "text": "Page <page/>"}
]
```

- `insert`: one of `after`, `before` (an `n`) or `at` (`start`, `end`).
- `replace` with `text` keeps the style, list, level and number. With `block` everything is new, the list included.
- `delete`: `n`, and `to` for a range.
- `set`: `style`, `list`, `level`, `restart`, `align`, `keep_with_next`, `page_break_before`; the text stays. `"list": null` takes the paragraph out of its list.
- `replace_text`: plain text, exact case, no marks. It must occur exactly once in what is searched (the whole document, or item `n` when you give one), unless you say `"all": true`. `"headers": true` also searches headers and footers. Best for a name or an amount: all formatting around it stays.
- `set_cell`: `row` and `col` count from 1, as the reading lists the cells. `text`, or `blocks` for several paragraphs.
- `set_header`, `set_footer`: `pages` is `all` (default), `first`, `other` or `even`.

### What the result tells

It shows the items that changed with two either side, under their new `n`, and:

| Key | Meaning | What to do |
|---|---|---|
| `dropped` | The old content held this and the new does not (a link, a field, formatting) | If it was not meant, `undo_docx_edit` and use `replace_text`, which leaves the rest alone. Tell the user what was lost |
| `touched_marks` | You rewrote or deleted something with a comment or a tracked change on it | Tell the user: someone was discussing that text |
| `anchors_moved` | Comments or bookmarks of deleted text now sit on the text beside it | Tell the user when they are comments |
| `renumbered` | Items after the edit now print another number | Check the cross-references (below) |
| `replace_text` | How many were replaced, and `skipped`: found inside a link, a field or a tracked change and left | Look at the skipped ones with `contains` |
| `deleted` | How many items were removed | Read on before the next edit: every later `n` moved |
| `tracked` | The call was made as tracked changes: the author and how many marks were written | Tell the user the changes are waiting for them in Word under that name |
| `next_start` | The result was cut short | `read_docx` from there |

**Cross-references are plain text.** "Clause 4.2" in a sentence does not follow the numbering. After an edit that renumbers, call `read_docx` with `contains` "clause" (and "Clause", "article", whatever the document uses), compare each reference with the numbers in the reading, and correct them with `replace_text` on that `n`.

## Tracked changes

`"track": {"author": "A. Example"}` in `edit_docx` makes the edits of that call as tracked changes, which the reader accepts or rejects in Word. Use it when someone else has to see what you changed. Ask whose name to use if you do not know it.

- Possible as tracked changes: `insert` of paragraphs, `delete` of paragraphs, `replace` with `text`, `replace_text`. Make other edits in a call without `track`.
- The last paragraph of a document cannot be deleted this way; replace its text.
- A paragraph that holds a content control, an equation or a one-piece field is refused for a tracked delete or rewrite; the refusal says so. `replace_text` on the words around it still works.
- Changes other people made stay as they are, pending, next to yours.
- A comment or bookmark on a paragraph you delete this way stays where it is, and the result names the item in `touched_marks`. Tell the user: once the deletion is accepted the comment marks an empty spot.
- A paragraph you rewrite this way (`replace` with `text`) keeps its comments where they stand. A comment on the old text is on the new text once the change is accepted; if the paragraph had several comments on separate parts, only the last is, and the others mark the spot where their text was. For a few words inside a commented paragraph, `replace_text` is the better tool: a comment stays exactly on its words as long as the words you replace do not run across the comment's edge.
- `replace_text` searches the text as you read it, so deleted text is not found at all. Text you can read that runs across the edge of a tracked change, or that lies in a change inside another change, is left alone and counted under `skipped`. Your own tracked changes count too, of this call and of earlier ones. So change a phrase once, in one `replace_text`, not in steps.
- The reading shows the document as if everything were accepted. A paragraph deleted this way stays listed with `"change": "deleted"`.

## What the plugin does not do

- It does not show the text of comments and footnotes, and does not write them. It counts them, and keeps them where you do not rewrite.
- It does not add images, charts, text boxes, tables of contents or merged cells, and does not change sections. Those in a file stay as they are.
- A table of contents in a file is one field over several items (each reads with `field` in `has`). `replace_text` leaves its lines alone. To remove it, delete all its items in one call; taking away only its last line is refused. Word rebuilds its lines when the user updates it.
- It does not open .doc, .docm, .dotx, .odt or PDF files, or files with a password. Ask for a .docx.
