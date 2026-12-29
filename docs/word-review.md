# Reviewed Word files

`document-kit/word-review` reads what a reviewer did to a Word file, and writes marks, comments and tracked
changes into one. It works on the file itself. The layout engine's reader (`document-kit/ream`) takes
insertions as final and drops deletions, which is right for drawing a page and useless for a review, so this
entry shares the engine's package reader, size limits, XML rules and symbol tables, and keeps every change.

## Reading

```ts
import { acceptedText, originalText, readWordReview } from 'document-kit/word-review'

const review = readWordReview(bytes) // throws WordFileError with a reason fit to show
for (const paragraph of review.paragraphs) {
  originalText(paragraph) // before the reviewer's tracked changes
  acceptedText(paragraph) // with all of them accepted
}
```

| Field | What it holds |
|---|---|
| `paragraphs` | Every paragraph in reading order, table cells included (`place` gives table, row and column). `pieces` are stretches with one look and one fate, deleted text included |
| `pieces[].revisions` | Insert, delete, move from, move to, with author and date, outermost first. `move` joins the two ends of a move |
| `pieces[].formatRevision` | A tracked change of look: what it was, and what changed in words |
| `paragraph.breakRevisions` | The paragraph's own end was added or deleted |
| `paragraph.marks`, `markEnds` | Bookmarks, at a character |
| `comments` | Author, initials, date, text, `parentId` for a reply, `resolved`, and the exact range. A comment without a place has no `range`. A date that is none, as LibreOffice writes for a comment without one, is left out |
| `notes` | Footnotes and endnotes; the piece of kind `note` says where each stands |
| `losses` | What is in the file and in none of the above: text boxes, embedded documents, changes in headers, footers and notes, page layout changes |
| `properties` | Custom document properties |

Offsets count the characters of all pieces, deleted ones included. An equation, picture, object or note
reference counts as one character (`OBJECT_CHARACTER`). An equation's OMML is in `math`, and `mathBefore`
when it was changed with tracking on.

Dates are as written. Word writes the reviewer's own clock with a `Z` behind it, so show them without moving
them between time zones.

## Writing

```ts
import { openWordEditor } from 'document-kit/word-review'

const editor = openWordEditor(bytes)
editor.addBookmarks([{ name: '_mark1', start: { paragraph: 3, offset: 0 }, end: { paragraph: 3, offset: 42 } }])
editor.addComments([{ key: 'a', author: 'Reviewer One', text: 'Why?', range }])
editor.deleteText(3, 10, 14, { author: 'Student Example', date: '2026-03-01T10:00:00Z' })
editor.insertText(3, 14, [{ text: 'is' }], { author: 'Student Example' })
const changed = editor.save()
```

- `addComments`: `parentKey` makes a reply, `resolved` closes the thread. Word shows one level of replies, so
  a reply to a reply hangs on the first comment.
- `deleteText`, `insertText`, `deleteParagraph`, `insertParagraphAfter` write tracked changes. New text takes
  the look of what is before it. Inserting never nests one person's insertion in another's.
- `setProperties` writes custom document properties.
- A name starting with `_` makes a bookmark Word does not list. Word allows 40 characters.
- Offsets are those of `editor.paragraphs()`. Deleted text stays in the file and keeps counting; inserted text
  starts to count. With several changes in one paragraph, go from its end to its start.

Parts that are not changed are written back byte for byte. The same input gives the same file.

## Using only this entry

`node scripts/pack-entry.mjs word-review <folder>` writes this entry as a package of its own, one file with its
dependencies inside, for an application that does not take the whole repository.

## Limits

- Moves are read, not written. A tracked change of formatting is read, not written.
- Text boxes are named in `losses`; changes inside them are not tracked one by one.
- Checked with files built to Word's own structures and files saved by LibreOffice.
- Old `.doc` files and files with a password are refused with a reason.

## Return text changes to a report

Keep the source outside the Word file. Use a stable key per editable paragraph, including
a heading, a list item or a plain table cell. Save the same source with the generated master.

```ts
import { reportField } from 'document-kit'
import { writeDocx } from 'document-kit/docx'
import { readReportEdits } from 'document-kit/word-review'

const fields = [{ key: 'heading', value: 'Results' }, { key: 'visits', value: '42' }]
const bytes = await writeDocx({ sections: [{ body: [
  { type: 'heading', level: 1, ...reportField(fields[0]!) },
  { type: 'table', rows: [{ cells: [reportField(fields[1]!)] }] }
] }] })
// Supply the bytes saved by the reviewer here.
const changes = readReportEdits(bytes, fields, { strict: true })
```

The result lists changed fields as `{ key, before, after }`. Review the changes, apply them to
a copy of the source and generate another master. A bookmark binds one entire paragraph.
A cell with several paragraphs needs a separate binding on each paragraph. The original
key and text determine the bookmark. Keep the corresponding source version. Checksums
detect accidental mismatches and provide no authentication.

The reader rejects missing, repeated, unknown and split bindings. Strict mode additionally
checks field order and rejects unbound paragraphs with text or objects in the body. Resolve
tracked changes before import, or explicitly choose `revisions: 'original'` or
`revisions: 'accepted'` for tracked text. Changes to paragraph breaks or tracked table rows
in bound fields require review. This operation brings back plain text only. It does not
apply comments, links, formatting, images, page furniture, layout or structural changes.
Use `readWordReview` for a review of those changes and the reader's limitations.
