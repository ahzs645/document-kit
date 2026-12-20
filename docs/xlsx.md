# document-kit/xlsx

`writeWorkbook(book)` builds an Excel workbook from data: the application says what each sheet holds and how it
looks, and the kit writes the `.xlsx` in the browser, with a report of anything it could not write. It is built on
the engine's own spreadsheet tree (`SheetDoc`) and xlsx writer, which `readXlsx` and `writeXlsx` expose for a
caller that reads a workbook, changes it and writes it again.

```ts
import { mergeStyles, themeRoles, writeWorkbook } from 'document-kit/xlsx'

const roles = themeRoles(appTheme)                        // header, group, label, value, note from the kit theme
const flagged = mergeStyles(roles.value, { font: { color: 'C00000' } })

const { bytes, losses } = writeWorkbook({
  properties: { title: 'QC batch 12', author: 'Analyst' },
  styles: { ...roles, result: { numFmt: '0.000', border: { all: 'thin' } } },
  sheets: [
    {
      name: 'QC',
      columns: [{ width: 14 }, { width: 10, style: 'value' }, 10],
      rows: [
        [{ value: 'Date', style: 'header' }, { value: 'Result', style: 'header' }, { value: 'Mean', style: 'header' }],
        [new Date(Date.UTC(2026, 0, 5)), { value: 10.2, style: 'result' }, { formula: 'AVERAGE($B$2:B2)', value: 10.2 }],
        [new Date(Date.UTC(2026, 0, 6)), { value: 11.9, style: flagged }, { formula: 'AVERAGE($B$2:B3)', value: 11.05 }],
      ],
      freeze: 'A2',
      validations: [{ range: 'D2:D200', type: 'list', source: 'Codes!$A$1:$A$12' }],
      conditionalFormats: [
        { range: 'B2:B200', rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['$F$1'], style: { fill: 'FFC7CE' } }] },
      ],
      protection: { password: 'unlock', editableRanges: [{ name: 'Results', range: 'B2:B200' }] },
      images: [{ data: logoPng, at: 'H1', width: 120, height: 40 }],
      textBoxes: [{ at: 'H4', to: 'L8', text: 'Results relate only to the items tested.', fill: 'FFFFE0' }],
      charts: [
        {
          type: 'line', at: 'H10', title: 'Control chart',
          xAxis: { date: true, numFmt: 'd-mmm' }, yAxis: { min: 8, max: 14 },
          series: [{ name: { ref: 'B1' }, values: 'B2:B3', categories: 'A2:A3', marker: { symbol: 'circle' }, line: { dash: 'dash' } }],
        },
      ],
      print: { orientation: 'landscape', paper: 'letter', fitTo: { width: 1, height: 0 }, area: 'A1:L40', titleRows: '1:1',
               footer: { left: '&D', right: 'Page &P of &N' } },
    },
    { name: 'Codes', rows: [['A'], ['B'], ['C']], hidden: true },
  ],
})
// losses: [] — or one entry per thing that did not make it into the file.
```

## The description

Everything is plain data. `workbook()` and `sheet()` check a description and return it frozen (bytes and dates
kept as given); `writeWorkbook` and `toSheetDoc` freeze what they are handed the same way, so a description cannot
change while it is written. The same description always gives the same bytes.

- **Cells.** A bare value (`string`, `number`, `boolean`, `Date`, `null`), or `{ value, formula, array, dynamic,
  error, style, link }`. A date is written as Excel's serial number by its **UTC** date and time (so
  `new Date(Date.UTC(2026, 10, 29))` is that day in every time zone; `excelSerial(2026, 11, 29)` gives the number
  directly) and takes `yyyy-mm-dd` unless its style has a number format. A `value` that is an array of runs is rich
  text. `link` is a web address or `{ location: "'Sheet'!A1" }`.
- **Formulas** are written without `=`, in Excel's English syntax (commas, `_xlfn.` prefixes for newer functions).
  The writer does not calculate: give `value`, what the formula comes to, and it is written as the cell's cached
  value, so a viewer that does not calculate, a data reader and the kit's own PDF show the right number. With any
  formula in the workbook, `<calcPr fullCalcOnLoad="1">` is set (`recalculateOnOpen: false` turns it off) and Excel
  recalculates when the file opens. A text result is written as `t="str"`, an error (`error: '#N/A'`) as `t="e"`.
  `array: 'F3:F7'` (or `true` for its own cell) writes a Ctrl+Shift+Enter array formula; `dynamic: true` writes an
  Excel 365 spilling formula with the dynamic-array metadata part.
- **Rows** are arrays of cells or `{ cells, height, hidden, style }`; **columns** are widths (characters) or
  `{ width, hidden, style }`. `cells: { B2: … }` places cells by address over what `rows` put. A row's or column's
  `style` is the style of its cells that give none and of the cells a user types in later; a cell's own style wins,
  then its row's, then its column's (they are not combined: combine them with `mergeStyles`).
- **Merges** are A1 ranges; a one-cell merge is left out and overlapping merges are refused.
- `freeze: 'B2'` freezes the rows above and the columns left of B2. `view` sets zoom, gridlines, headings, zeros,
  page-break preview, right-to-left, the selected tab and the active cell. `tabColor`, `hidden` (`true` or
  `'very'`), `defaultRowHeight` (points) and `defaultColumnWidth` (characters) are the sheet's.
- **Validations**: `list` from `values` (written into the rule, at most 255 characters) or a `source` range or name;
  `whole`, `decimal`, `date`, `time`, `textLength` with `formula1`/`formula2` (numbers, dates or formulas) and an
  `operator` (`between` by default); `custom` with a formula. A rule whose list or bound names another sheet is
  written in the 2010 extension (`x14:dataValidation`), where Excel writes it; the rest in the main section.
- **Conditional formats**: `cellIs`, `expression`, the text tests, `duplicateValues`/`uniqueValues`, `top10`,
  `colorScale` and `dataBar`. A rule's `style` is a cell style; its font, fill, border and number format go into the
  workbook's differential formats.
- **Protection**: `protection: true`, or `{ password, allow, editableRanges }`. Everything not in `allow` is locked
  (`allow: { formatColumns: true, sort: true }`). A plain-text password is stored as Excel's legacy hash, which
  deters and does not protect; `sha512Password(password, { salt })` makes the SHA-512 hash Excel 2013 and later
  write. A cell's style says whether it is locked or its formula hidden (`protection: { locked: false }`). The
  workbook's own `protection` locks its structure and windows.
- **Pictures** (`images`) and **text boxes** (`textBoxes`) are placed from the top-left of a cell `at`, either
  `width` × `height` points (they move with the cells, keeping their size) or to the bottom-right of cell `to`
  (they move and size with the cells). A PNG or JPEG with neither is placed at its own size. `printed: false` keeps
  one on screen and off the page. A text box has paragraphs of runs, a font, a fill, an outline, alignment, padding.
- **Charts** (`charts`): `line`, `scatter`, `column`, `bar`, `area`, `pie`. Each series names the cell ranges of its
  values and categories (a bare range is on the chart's sheet; `Data!B2:B40` reads another) and its name as text or
  `{ ref }`. The builder writes the references and, beside them, the values those ranges hold now, read from the
  workbook it is writing. A series sets its colour, line width and dash, `line: false` (markers only) and its
  marker; the axes set titles, `min`/`max`, `majorUnit`, number format, gridlines, and `date: true` for a date
  axis.
- **Tables** (`tables`) are Excel tables over a range whose first row is the header. `formulas` makes columns
  calculated: `{ Length: 'LEN(Entries[[#This Row],[Text]])' }` is the formula Excel fills into the column's new rows
  (the cells already in the range keep what `rows` gave them).
- **Notes** (`notes`) are cell comments in Excel's legacy form: `{ at: 'B1', text, author, width, height, shown }`.
  The text is a string or runs; with an `author` it starts with the author's name in bold, as Excel writes it. The
  box is 108 × 59.25 points unless `width` and `height` say otherwise, placed where Excel puts a new note (a column
  to the right, from the row above) and hidden until the pointer is over the cell unless `shown`.
- **Print**: orientation, paper (`letter`, `a4`, … or Excel's number), scale or `fitTo`, margins (inches), the
  print `area` and title rows and columns (written as the `_xlnm` names), gridlines, headings, centring, header and
  footer (`{ left, center, right }` in Excel's `&` codes), page breaks.
- The workbook: `properties` (title, subject, author, keywords, company, manager, created, modified), `theme` (a
  theme part with its colours and fonts; `false` for none), `font` (the body font every cell starts from), `styles`
  (named roles a cell gives by name), `names` (defined names, workbook-wide or for one sheet), `activeSheet`,
  `protection`, `date1904`.

## Styles

A style is a plain object: `font` (`name`, `size`, `bold`, `italic`, `underline`, `strike`, `color`, `vertAlign`),
`fill` (a colour, or `{ pattern, color, background }`), `border` (`all`, `top`, `right`, `bottom`, `left`,
`diagonal`, each a line style or `{ style, color }`), `alignment` (`horizontal`, `vertical`, `wrap`, `indent`,
`rotation`, `shrink`), `numFmt` (a format code) and `protection` (`locked`, `hidden`). Colours are six hex digits.

The workbook keeps one `<xf>` per distinct look, found by a canonical key of the normalised style (as XlsxWriter
does), and shares fonts, fills, borders and number formats the same way, so a style used by a thousand cells is one
entry. A built-in number format (`0.00`, `0%`, `@`, …) is written by its id; any other gets an id from 164. The two
fills every workbook starts with (`none`, `gray125`) are put first. Styles are values: `mergeStyles(base, …more)`
makes a new one from others, part by part, the later winning, without touching any of them.

A style with a `name` is also a **named cell style**: Excel lists it in its Cell Styles gallery, and a person who
edits the workbook finds the report's roles there. `themeRoles(theme)` gives the five roles a report table is made
of — `header`, `group`, `label`, `value`, `note` — from the kit's document theme (`src/model/theme.ts`: the body
font at the table's size, the header fill and text, the group and label fills, the note text, and the table's inner
and outer rules as the nearest Excel line), already named, so a workbook that goes with a report looks like it.

## Native PivotTables

Set `pivot` on a dedicated sheet. The builder creates its visible cells, field definitions and cache
from the same rows. An Excel user can change the layout and refresh the pivot after editing a record.
The original source range stays fixed. Regenerate the file to add rows or fields.

```ts
import { writeWorkbook } from 'document-kit/xlsx'

const { bytes } = writeWorkbook({
  sheets: [
    { name: 'Data', rows: [
      ['Year', 'Series', 'Run', 'Amount'],
      [2028, 'A', 1, 24.5],
      [2028, 'A', 2, 31.2],
      [2029, 'B', 1, 0],
    ] },
    {
      name: 'Review',
      pivot: {
        source: 'Data', rows: ['Year', 'Series'], columns: ['Run'],
        value: 'Amount', aggregate: 'sum', caption: 'Total amount', numFmt: '#,##0.00',
      },
    },
  ],
})
```

- Put a header and at least one record in `rows` starting at A1, without merged cells or `cells` overrides.
  Header names must be unique even ignoring case. Use numbers, strings, booleans or blanks. A styled cell
  or formula with a supplied scalar result also works. The source sheet can follow the pivot.
- Set one or more row fields and optionally column fields, outermost first. Use distinct fields on the axes
  and as the single measure. Groups follow the first appearance of each field's values within the source.
  All records contribute, including hidden rows. Supply only the records appropriate to the report.
- Choose `sum`, `count`, `average`, `min`, `max`, `var` or `stdDev`. Count includes non-empty text and boolean
  values. Other statistics require numeric data. Empty strings and absent values are missing. An unobserved
  combination stays blank and an observed zero stays numeric. Sample variance and standard deviation are
  blank in the preview with fewer than two observations. A spreadsheet application may show an error on
  refresh for that undefined statistic. Grand totals and subtotals start disabled. Some applications drop
  those settings on resave.
- Use `headerStyle` for a style or named role, `caption` for the measure heading and `numFmt` for the values.
  The pivot writes its own rows starting at A1. Set column widths, freeze panes and print settings as usual.
  When a chart refers to these cells, its range stays fixed even if someone rearranges the pivot in Excel.
- The builder limits the source to 1,000,000 cells and the rectangular pivot result to 250,000 cells, within
  Excel's own sheet bounds. This bounds the memory cost of turning sparse observations into a grid.
- `writeWorkbook` and `writeXlsx(toSheetDoc(spec))` both retain the authored pivot. Its cells and cache
  represent that exact source snapshot. Rebuild from a changed spec to update both. The separate file
  reader imports a pivot as a display grid and flags the loss if that imported tree is written again.

## Include Excel inside a Word report

The same workbook can supply an editable Word table and an independent Excel object. The object is optional
and appears at the end of the last section. The icon opens the complete workbook in desktop Word when the
reader supports embedded objects and the local security policy allows it.

```ts
import { document, section, spreadsheet } from 'document-kit'
import { writeDocx } from 'document-kit/docx'

const report = document([section([spreadsheet(bytes, { sheet: 'Review' })])])
const word = await writeDocx(report, { embeddedWorkbook: { bytes, name: 'Results.xlsx' } })
```

Use a trusted workbook generated by your application. The writer checks the package format and rejects macro
projects, nested objects and non-XLSX content types. This format check cannot establish the safety of
third-party content or formulas. The displayed file name defaults to `Workbook.xlsx`. The internal package
part is always `word/embeddings/Workbook.xlsx`. It contains the exact original bytes, including all source
and hidden sheets. Include only data the recipient may see. The Word table and workbook are independent
copies. Provide the separate XLSX as well for browser and mobile readers, print and PDF.

## Reading and writing a workbook

`readXlsx(bytes)` reads a workbook into the `SheetDoc` tree and `writeXlsx(doc, { fullCalcOnLoad? })` writes one.
Read and written, a workbook keeps:

- values, shared strings with their rich-text runs, every cell style (number formats, fonts, fills, borders,
  alignment, cell protection), named cell styles, differential formats and table styles;
- formulas: normal, shared (master and dependents, as written), array, dynamic array, data table, with their cached
  values; `calcPr`;
- merges, column widths, hidden columns and rows, column and row default styles, the sheet's default row height,
  row heights;
- the tab colour, the window (gridlines, zoom, page-break view, headings, zeros, selection, frozen panes), hidden and
  very hidden sheets, the active tab;
- sheet protection (agile or legacy hash, every flag as written), protected ranges, workbook protection;
- data validations, the 2010-extension ones (cross-sheet lists) included; conditional formatting; sparklines;
  tables; hyperlinks (external and in-workbook); defined names;
- the page set-up, margins, print options, breaks, every header and footer;
- pictures and charts at the cells they were pinned to; a chart part's own XML as it was (its cell references,
  axes, markers and line styles), unless it refers to parts of its own; drawn shapes as text boxes (their box, preset
  outline, fill, line and text);
- legacy notes (comments) with their runs and boxes; a table's calculated column formulas;
- the theme part, byte for byte; `docProps/core.xml` and `app.xml` (application, company, manager).

Writing the tree it read gives the same tree again, and writing that gives the same bytes.

## The loss report

`losses` lists what the tree carries, or the source package held, that the file does not: a threaded comment's
conversation (written as a note), slicers, form
and ActiveX controls, imported pivot tables (written as plain cells), a picture in a cell (a rich value; its stand-in value
is kept), embedded objects, a chart that refers to parts of its own (redrawn from its cache), a group of shapes or a
shape with a custom outline, a shape's gradient, shadow or rotation, a picture in a format that cannot be embedded,
theme colour references (written as the RGB they resolve to), and every package part nothing models (macros,
custom XML, external links, printer settings, chart style parts, …), one entry per kind. An empty list means nothing
was left behind that the tree knew of.

## What it does not do

- It does not calculate. A formula's cached value is what the caller gives (or Excel computes on open).
- It writes no threaded comments (only notes), slicers, pivot tables, sparkline groups beyond the flat model, form
  controls, macros or in-cell pictures.
- A chart the builder writes is one chart group (no combination charts, secondary axes, trendlines, error bars or
  data labels yet); a chart read from a file is kept as its own XML, or redrawn from the kit's chart model, which
  keeps type, series, categories, colours, title and legend only.
- Colours are written as RGB, never as theme references.
- Untested in Excel itself in the kit's checks: the output is checked by reading it back, by SheetJS when it is
  installed (`DOCUMENT_KIT_SHEETJS=/path/to/xlsx.mjs npm test`), and by hand with openpyxl.
