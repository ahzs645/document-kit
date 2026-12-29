# Fillable PDFs

`document-kit/pdf-form` reads the fields of a fillable PDF and builds a Word document that looks like the form, with
the answers in place. It reads the PDF's own objects and does not load the layout engine.

```ts
import { readPdfForm, pdfFormDocument } from 'document-kit/pdf-form'
import { writeDocx } from 'document-kit/docx'

const form = readPdfForm(pdfBytes) // or readPdfForm(pdfBytes, { password })
const name = form.fields.find((field) => field.name === 'sample_name')!

const { document, issues } = pdfFormDocument(form, pagePictures, { [name.id]: 'Ada Example' })
const docx = await writeDocx(document)
```

## Reading

`readPdfForm` gives `pages` (each page's size as shown), `fields`, page by page in the order each page lists them, and
`listed`, the form's own list of its fields.

| Field | What it holds |
|---|---|
| `id` | `page:index`, unique in the form. Answers go in under it |
| `name` | The full field name. A field shown in several places, or the buttons of one radio group, share it |
| `kind` | `text`, `checkbox`, `radio`, or `dropdown` (a list box too) |
| `x`, `y`, `width`, `height` | Its box in points from the top-left corner of the page as shown, turn and crop applied |
| `readOnly`, `required`, `label` | As the PDF states them; `label` is the tooltip |
| `hidden` | The PDF does not show it |
| `multiline`, `comb`, `maxLength`, `align`, `value` | Text fields |
| `onValue`, `checked` | Check boxes and radio buttons: what the button stands for, and whether it is on. `/Opt` values are used where the field has them. `onValue` is absent when the PDF does not say |
| `options`, `selected`, `multiple` | Dropdowns: `{ value, label }` choices, the values chosen, and whether a list box takes several |

Push buttons and signature fields are not in `fields`. A form made only of XFA (Adobe LiveCycle) has no such fields, and
reads as a PDF without any. Bytes that are no PDF stop it with an error; a password that does not open the file throws
`WrongPasswordError`.

`listed` is for an application that takes the form apart rather than filling it in. It has each field name once, in the
form's own order, which need not be the order on the page:

| Listing | What it holds |
|---|---|
| `name`, `readOnly`, `required` | As in `fields` |
| `kind` | One of the kinds above, `button` (one to press) or `signature` |
| `places` | Each control: its `page`, its `rect` (left, bottom, right, top in the page's own coordinates, before turn and crop), and the `id` it has in `fields`. In the order the field lists them, by which other tools count them. Empty for a field on no page |

## The Word document

Each page is a picture of the PDF's page behind the text, with a text frame over every field. It is an ordinary kit
document: `document-kit/docx` writes it, and `document-kit/layout` turns that into a PDF.

- **Page pictures** come from the application, one `ImageData` a page or null for a white page. The kit does not draw
  PDF pages. Draw them without the form's own answers, which would show under the new ones.
- **Answers** are by field id. `true` ticks a box. Text goes in any field. Rich text goes in run by run, so a template
  engine's tags stay whole in runs of their own. A text field without an answer gets an empty frame to type in.
- **Options**: `font` (Arial), `tick` (`X`), `outline` (a light line round every field; off), `title`.
- A one-line field has an exact height, so an answer that is too long is cut off at its box. A field of several lines
  grows. `comb` fields are set as ordinary text, not one character to a box.

## Issues

An answer that is cut off looks like a complete one, so check `issues` and show them before the file is used.
`pdfFormIssues(form, answers, { font })` finds the same ones without making the document, to warn while a form is being
filled in.

| Kind | Meaning |
|---|---|
| `overflow` | Longer than its box, measured with the standard widths of Arial, Times or Courier. One that only just fits can be named too. Other fonts are not measured |
| `tooLong` | More characters than the field's `maxLength` |
| `hidden` | The PDF does not show the field; the answer is left out |
| `unknownField` | No field has that id; the answer is left out |

`overflow` and `tooLong` answers are still in the document. Rich text is not checked, since a template's tags are not
the text that prints.
