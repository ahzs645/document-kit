/**
 * The workbook builder: a workbook described as plain data, compiled to the kit's spreadsheet tree (`SheetDoc`) and
 * written by its xlsx writer. The caller says what each sheet holds — values, formulas with the values they come
 * to, styles, merges, validations, conditional formats, protection, pictures, text boxes, charts, print set-up —
 * and the builder does the bookkeeping a workbook file needs: the shared strings, the style table (one entry per
 * distinct look), the two fills every workbook starts with, the dimensions, the print-area names.
 */
import type {
  CfOperator,
  CfRule,
  Cfvo,
  ConditionalFormat,
  DataValidation,
  DataValidationType,
  DefinedName,
  ExcelTable,
  HeaderFooter,
  HyperlinkRef,
  MergedRange,
  ParsedWorksheet,
  ProtectedRange,
  ProtectionPassword,
  RowHeight,
  SheetProtection,
  SheetRichRun,
  WorksheetCell,
  XlsxFont,
  XlsxPageSetup,
} from '../ream/core/spreadsheet-model'
import type {
  Sheet,
  SheetChartRef,
  SheetComment,
  SheetDoc,
  SheetDrawingAnchor,
  SheetImageRef,
  SheetTextBox,
  SheetTextParagraph,
} from '../ream/core/ir/sheet'
import type { WriteResult } from '../ream/core/ir/adapters'
import { ResourceStore } from '../ream/core/ir/resources'
import { writeXlsx } from '../ream/excel/xlsx-writer'
import { imageInfo, POINTS_PER_PIXEL } from '../model/image'
import { cellAddress, parseCell, parseRange, parseRanges, quoteSheet, rangeAddress } from './address'
import type { CellStyle, Color, FontStyle } from './style'
import { StyleTable, mergeStyles, normalizeColor } from './style'
import type { WorkbookTheme } from './theme'
import { themeXml } from './theme'
import type { ChartSpec, RangeData } from './chart'
import { chartXml } from './chart'
import { legacyPasswordHash } from './password'
import { preparePivot, type PivotSpec } from './pivot'

// ── the description ─────────────────────────────────────────────────────────

/** A cell's value: text, a number, true/false, a date (by its UTC date and time), or nothing. */
export type CellValue = string | number | boolean | Date | null

/** A run of text in a cell or a text box with a look of its own. */
export interface TextRun {
  readonly text: string
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strike?: boolean
  readonly color?: Color
  readonly size?: number
  readonly font?: string
  readonly vertAlign?: 'superscript' | 'subscript'
}

/** A link from a cell: a web address, or a place in the workbook (`'Sheet2!A1'`). */
export type CellLink = string | { readonly url?: string; readonly location?: string; readonly tooltip?: string }

/**
 * A cell given in full. `formula` is written without its `=`; `value` is what it comes to, which the builder writes
 * as the cell's cached value so a viewer that does not calculate (and the kit's own PDF) shows the right number.
 * `array` makes it an array formula over a range (`true`: its own cell); `dynamic` makes that a spilling Excel 365
 * formula. `style` is a style or the name of one in the workbook's `styles`.
 */
export interface CellSpec {
  readonly value?: CellValue | ReadonlyArray<TextRun>
  readonly formula?: string
  readonly array?: string | true
  readonly dynamic?: boolean
  /** An error value (`'#N/A'`, `'#DIV/0!'`, …), as the value or as a formula's result. */
  readonly error?: string
  readonly style?: CellStyle | string
  readonly link?: CellLink
}

/** A cell: a bare value, or a {@link CellSpec}. */
export type Cell = CellValue | undefined | CellSpec

/** A row given with its own settings. Height is points. */
export interface RowSpec {
  readonly cells?: ReadonlyArray<Cell>
  readonly height?: number
  readonly hidden?: boolean
  /** The style of the row's cells that give none, and of the cells a user types into later. */
  readonly style?: CellStyle | string
}

/** A column's width (characters, as Excel counts them), visibility and default style. */
export interface ColumnSpec {
  readonly width?: number
  readonly hidden?: boolean
  readonly style?: CellStyle | string
}

/** A data validation over one or more ranges. */
export interface ValidationSpec {
  readonly range: string
  readonly type: Exclude<DataValidationType, 'none'>
  /** A list's items, written into the rule (`"a,b,c"`). */
  readonly values?: ReadonlyArray<string | number>
  /** A list's source: a range or a name, on this sheet or another (`"Codes!$A$2:$A$40"`). */
  readonly source?: string
  readonly operator?:
    | 'between'
    | 'notBetween'
    | 'equal'
    | 'notEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'greaterThan'
    | 'greaterThanOrEqual'
  /** The bound(s) of a number, date, time or length rule; a formula for `custom`. */
  readonly formula1?: string | number | Date
  readonly formula2?: string | number | Date
  /** An empty cell passes (default true). */
  readonly allowBlank?: boolean
  /** A list shows its in-cell dropdown (default true). */
  readonly dropdown?: boolean
  readonly prompt?: { readonly title?: string; readonly message: string }
  readonly error?: { readonly title?: string; readonly message: string; readonly style?: 'stop' | 'warning' | 'information' }
}

/** One conditional-format rule. A rule with a `style` paints matching cells with it (font, fill, border, format). */
export type ConditionalRule =
  | {
      readonly type: 'cellIs'
      readonly operator: CfOperator
      readonly values: ReadonlyArray<string | number>
      readonly style: CellStyle
    }
  | { readonly type: 'expression'; readonly formula: string; readonly style: CellStyle }
  | {
      readonly type: 'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith'
      readonly text: string
      readonly style: CellStyle
    }
  | { readonly type: 'duplicateValues' | 'uniqueValues'; readonly style: CellStyle }
  | {
      readonly type: 'top10'
      readonly rank: number
      readonly percent?: boolean
      readonly bottom?: boolean
      readonly style: CellStyle
    }
  | { readonly type: 'colorScale'; readonly colors: ReadonlyArray<Color>; readonly stops?: ReadonlyArray<Cfvo> }
  | { readonly type: 'dataBar'; readonly color: Color }

/** Conditional formatting over one or more ranges. */
export interface ConditionalFormatSpec {
  readonly range: string
  readonly rules: ReadonlyArray<ConditionalRule>
}

/** A password: plain text (stored as Excel's legacy hash) or a hash made beforehand ({@link sha512Password}). */
export type Password = string | ProtectionPassword

/** Sheet protection: what a user may still do. Everything not allowed is locked. */
export interface ProtectionSpec {
  readonly password?: Password
  readonly allow?: {
    readonly selectLockedCells?: boolean
    readonly selectUnlockedCells?: boolean
    readonly formatCells?: boolean
    readonly formatColumns?: boolean
    readonly formatRows?: boolean
    readonly insertColumns?: boolean
    readonly insertRows?: boolean
    readonly insertHyperlinks?: boolean
    readonly deleteColumns?: boolean
    readonly deleteRows?: boolean
    readonly sort?: boolean
    readonly autoFilter?: boolean
    readonly pivotTables?: boolean
    readonly objects?: boolean
    readonly scenarios?: boolean
  }
  /** Ranges users may edit on the protected sheet ("Allow Users to Edit Ranges"). */
  readonly editableRanges?: ReadonlyArray<{ readonly name: string; readonly range: string; readonly password?: Password }>
}

/**
 * Where a drawing goes: from the top-left corner of cell `at` (plus `offset`, points), either `width` × `height`
 * points (it moves with the cells, keeping its size) or to the bottom-right corner of cell `to` (it moves and sizes
 * with the cells between).
 */
export interface Placement {
  readonly at: string
  readonly to?: string
  readonly width?: number
  readonly height?: number
  readonly offset?: { readonly x?: number; readonly y?: number }
  /** False: shown on screen, left off the printed page. Default true. */
  readonly printed?: boolean
}

/** A picture. Without a size or `to`, a PNG or JPEG is placed at its own size (96 pixels to the inch). */
export interface ImageSpec extends Placement {
  readonly data: Uint8Array
  readonly name?: string
  readonly altText?: string
}

/** A paragraph of a text box: text, or runs, with an alignment. */
export type TextBoxParagraph =
  | string
  | { readonly runs: ReadonlyArray<TextRun | string>; readonly align?: 'left' | 'center' | 'right' | 'justify' }

/** A text box: a drawn box with styled text, a fill and an outline. */
export interface TextBoxSpec extends Placement {
  /** The text: a string (each line a paragraph) or paragraphs. */
  readonly text: string | ReadonlyArray<TextBoxParagraph>
  /** The font of text that names none. */
  readonly font?: FontStyle
  readonly fill?: Color
  readonly border?: Color | { readonly color: Color; readonly width?: number }
  readonly align?: 'left' | 'center' | 'right' | 'justify'
  readonly verticalAlign?: 'top' | 'middle' | 'bottom'
  /** Inner margins, points. */
  readonly padding?: { readonly top?: number; readonly right?: number; readonly bottom?: number; readonly left?: number }
  readonly wrap?: boolean
  readonly name?: string
  /** False lets a user move the box on a protected sheet. */
  readonly locked?: boolean
}

/** A header or footer: the left, centre and right parts, in Excel's `&` codes (`&P` page, `&N` pages, `&D` date). */
export interface HeaderFooterText {
  readonly left?: string
  readonly center?: string
  readonly right?: string
}

/** How the sheet prints. Margins are inches. */
export interface PrintSpec {
  readonly orientation?: 'portrait' | 'landscape'
  readonly paper?: 'letter' | 'legal' | 'a4' | 'a3' | 'a5' | 'tabloid' | number
  readonly scale?: number
  /** Fit to so many pages wide and tall (0: as many as it takes). */
  readonly fitTo?: { readonly width?: number; readonly height?: number }
  readonly margins?: {
    readonly top?: number
    readonly bottom?: number
    readonly left?: number
    readonly right?: number
    readonly header?: number
    readonly footer?: number
  }
  /** The range that prints (`'A1:H60'`). */
  readonly area?: string
  /** Rows repeated at the top of every page (`'1:3'`) and columns at the left (`'A:B'`). */
  readonly titleRows?: string
  readonly titleColumns?: string
  readonly gridLines?: boolean
  readonly headings?: boolean
  readonly center?: { readonly horizontal?: boolean; readonly vertical?: boolean }
  readonly header?: string | HeaderFooterText
  readonly footer?: string | HeaderFooterText
  /** Page breaks after these rows (1-based) and columns (1-based). */
  readonly breaks?: { readonly rows?: ReadonlyArray<number>; readonly columns?: ReadonlyArray<number> }
}

/** The sheet's window: zoom (percent), gridlines, headings, zeros, the view, the selected tab and cell. */
export interface ViewSpec {
  readonly zoom?: number
  readonly gridLines?: boolean
  readonly headings?: boolean
  readonly zeros?: boolean
  readonly mode?: 'normal' | 'pageBreakPreview' | 'pageLayout'
  readonly rightToLeft?: boolean
  readonly selected?: boolean
  readonly activeCell?: string
  readonly topLeftCell?: string
}

/** An Excel table (ListObject) over a range whose first row is its header. */
export interface TableSpec {
  readonly range: string
  readonly name?: string
  /** A built-in table style (`'TableStyleMedium2'`). */
  readonly style?: string
  /** The column names; default: the header row's text. */
  readonly columns?: ReadonlyArray<string>
  readonly autoFilter?: boolean
  readonly stripes?: boolean
  /**
   * Calculated columns, by column name: the formula (without `=`) Excel fills into the column's new rows
   * (`{ Length: 'LEN(Table1[[#This Row],[Text]])' }`). The cells already in the range keep what `rows` gave them.
   */
  readonly formulas?: Readonly<Record<string, string>>
}

/**
 * A cell note (a legacy comment): flagged by a red corner in its cell, shown in a box when the pointer is over it, or
 * all the time when `shown`. With an `author`, the text starts with the author's name in bold, as Excel writes it.
 */
export interface NoteSpec {
  /** The cell the note belongs to (`'B1'`). */
  readonly at: string
  readonly text: string | ReadonlyArray<TextRun | string>
  readonly author?: string
  /** The box's size in points (default 108 × 59.25, Excel's own). */
  readonly width?: number
  readonly height?: number
  readonly shown?: boolean
}

/** One sheet. */
export interface SheetSpec {
  /** Native Excel PivotTable with computed output, occupying its own sheet. */
  readonly pivot?: PivotSpec
  readonly name: string
  /** Columns by index (0 = A): a width, or a {@link ColumnSpec}. */
  readonly columns?: ReadonlyArray<ColumnSpec | number | null | undefined>
  /** Rows from the top (or from `startRow`): each an array of cells, or a {@link RowSpec}. */
  readonly rows?: ReadonlyArray<ReadonlyArray<Cell> | RowSpec | null | undefined>
  /** The 1-based row `rows` starts at (default 1). */
  readonly startRow?: number
  /** Cells by address, over whatever `rows` put there (`{ B2: 'Total', C2: { formula: 'SUM(C3:C9)' } }`). */
  readonly cells?: Readonly<Record<string, Cell>>
  readonly merges?: ReadonlyArray<string>
  /** Freeze the rows above and the columns left of a cell (`'B2'`), or counts. */
  readonly freeze?: string | { readonly rows?: number; readonly columns?: number }
  readonly validations?: ReadonlyArray<ValidationSpec>
  readonly conditionalFormats?: ReadonlyArray<ConditionalFormatSpec>
  readonly protection?: true | ProtectionSpec
  readonly images?: ReadonlyArray<ImageSpec>
  readonly textBoxes?: ReadonlyArray<TextBoxSpec>
  readonly charts?: ReadonlyArray<ChartSpec>
  readonly tables?: ReadonlyArray<TableSpec>
  readonly notes?: ReadonlyArray<NoteSpec>
  readonly print?: PrintSpec
  readonly view?: ViewSpec
  readonly tabColor?: Color
  readonly hidden?: boolean | 'very'
  /** Points. */
  readonly defaultRowHeight?: number
  /** Characters. */
  readonly defaultColumnWidth?: number
}

/** The workbook's document properties. */
export interface WorkbookProperties {
  readonly title?: string
  readonly subject?: string
  readonly author?: string
  readonly keywords?: string
  readonly company?: string
  readonly manager?: string
  readonly application?: string
  readonly created?: Date
  readonly modified?: Date
}

/** A workbook. */
export interface WorkbookSpec {
  readonly sheets: ReadonlyArray<SheetSpec>
  readonly properties?: WorkbookProperties
  /** The theme part; `false` writes none. Default: an Office-style theme. */
  readonly theme?: WorkbookTheme | false
  /** The body font every cell starts from (default: the theme's body font, 11 pt). */
  readonly font?: FontStyle
  /** Named styles (roles) a cell can give by name: `{ style: 'header' }`. */
  readonly styles?: Readonly<Record<string, CellStyle>>
  /** Defined names: a workbook name, or one local to a sheet. */
  readonly names?: ReadonlyArray<{ readonly name: string; readonly value: string; readonly sheet?: string }>
  /** The sheet shown when the file opens (index or name). */
  readonly activeSheet?: number | string
  /** Excel recalculates every formula when the file opens. Default: true when the workbook has a formula. */
  readonly recalculateOnOpen?: boolean
  readonly protection?: { readonly structure?: boolean; readonly windows?: boolean; readonly password?: Password }
  readonly date1904?: boolean
}

// ── immutability ───────────────────────────────────────────────────────────

/**
 * A frozen copy of a description, so the values handed to the builder cannot change under it (bytes and dates are
 * kept as given). Shared parts stay shared: one style object used by a thousand cells is one frozen copy.
 */
function frozenCopy<T>(value: T, seen = new Map<unknown, unknown>()): T {
  if (typeof value !== 'object' || value === null) return value
  if (value instanceof Uint8Array || value instanceof Date) return value
  if (Object.isFrozen(value)) return value
  const known = seen.get(value)
  if (known !== undefined) return known as T
  if (Array.isArray(value)) {
    const out: Array<unknown> = []
    seen.set(value, out)
    for (const item of value) out.push(frozenCopy(item, seen))
    return Object.freeze(out) as T
  }
  const out: Record<string, unknown> = {}
  seen.set(value, out)
  for (const [k, v] of Object.entries(value as Record<string, unknown>)) out[k] = frozenCopy(v, seen)
  return Object.freeze(out) as T
}

/** A sheet description, checked and frozen. */
export function sheet(spec: SheetSpec): SheetSpec {
  if (!spec.name || spec.name.length > 31 || /[\\/?*[\]:]/.test(spec.name)) {
    throw new Error(`document-kit/xlsx: "${spec.name}" is not a sheet name Excel accepts`)
  }
  return frozenCopy(spec)
}

/** A workbook description, checked and frozen. Sheet names must be unique (ignoring case). */
export function workbook(spec: WorkbookSpec): WorkbookSpec {
  const seen = new Set<string>()
  for (const s of spec.sheets) {
    sheet(s)
    const key = s.name.toLowerCase()
    if (seen.has(key)) throw new Error(`document-kit/xlsx: two sheets are called "${s.name}"`)
    seen.add(key)
  }
  if (spec.sheets.length === 0) throw new Error('document-kit/xlsx: a workbook needs a sheet')
  return frozenCopy(spec)
}

/** A cell style, frozen; the builder then finds it in its style table at once. */
export function style(s: CellStyle): CellStyle {
  return frozenCopy(s)
}

// ── values ─────────────────────────────────────────────────────────────────

const DAY_MS = 86_400_000
const EPOCH_1900 = Date.UTC(1899, 11, 30)
const EPOCH_1904 = Date.UTC(1904, 0, 1)

/**
 * A date as Excel's serial number, by its UTC date and time (so `new Date(Date.UTC(2026, 10, 29))` is
 * 29 November 2026 wherever the code runs).
 */
export function excelDate(date: Date, date1904 = false): number {
  return (date.getTime() - (date1904 ? EPOCH_1904 : EPOCH_1900)) / DAY_MS
}

/** Excel's serial number for a calendar date and time, with no time zone involved. Month is 1-12. */
export function excelSerial(year: number, month: number, day: number, hours = 0, minutes = 0, seconds = 0): number {
  return excelDate(new Date(Date.UTC(year, month - 1, day, hours, minutes, seconds)))
}

function isSpec(cell: Cell): cell is CellSpec {
  return typeof cell === 'object' && cell !== null && !(cell instanceof Date)
}

// ── compiling ──────────────────────────────────────────────────────────────

const PAPER: Readonly<Record<string, number>> = { letter: 1, tabloid: 3, legal: 5, a3: 8, a4: 9, a5: 11 }

interface Ctx {
  readonly styles: StyleTable
  readonly roles: Readonly<Record<string, CellStyle>>
  readonly strings: Array<string>
  readonly stringIds: Map<string, number>
  readonly runs: Array<ReadonlyArray<SheetRichRun> | undefined>
  readonly resources: ResourceStore
  readonly chartParts: Map<string, string>
  readonly date1904: boolean
  readonly pendingCharts: Array<{ path: string; spec: ChartSpec; sheetName: string }>
  chartCount: number
  formulas: boolean
  readonly dateStyles: WeakMap<object, CellStyle>
}

const DEFAULT_DATE_STYLE: CellStyle = Object.freeze({ numFmt: 'yyyy-mm-dd' })

function resolveStyle(ctx: Ctx, s: CellStyle | string | undefined): CellStyle | undefined {
  if (s === undefined) return undefined
  if (typeof s !== 'string') return s
  const found = ctx.roles[s]
  if (!found) throw new Error(`document-kit/xlsx: no style called "${s}" in the workbook's styles`)
  return found
}

function sharedString(ctx: Ctx, text: string, runs?: ReadonlyArray<SheetRichRun>): number {
  if (runs) {
    ctx.strings.push(text)
    ctx.runs[ctx.strings.length - 1] = runs
    return ctx.strings.length - 1
  }
  const found = ctx.stringIds.get(text)
  if (found !== undefined) return found
  ctx.strings.push(text)
  ctx.stringIds.set(text, ctx.strings.length - 1)
  return ctx.strings.length - 1
}

function richRun(r: TextRun | string): SheetRichRun {
  if (typeof r === 'string') return { text: r }
  return {
    text: r.text,
    ...(r.bold ? { bold: true } : {}),
    ...(r.italic ? { italic: true } : {}),
    ...(r.underline ? { underline: true } : {}),
    ...(r.strike ? { strike: true } : {}),
    ...(r.color !== undefined ? { colorHex: normalizeColor(r.color) } : {}),
    ...(r.size !== undefined ? { sizePt: r.size } : {}),
    ...(r.font !== undefined ? { fontName: r.font } : {}),
    ...(r.vertAlign ? { vertAlign: r.vertAlign } : {}),
  }
}

// A date needs a date format; one given a style without a format gets yyyy-mm-dd over it.
function withDateFormat(ctx: Ctx, s: CellStyle | undefined): CellStyle {
  if (!s) return DEFAULT_DATE_STYLE
  if (s.numFmt !== undefined) return s
  const known = ctx.dateStyles.get(s)
  if (known) return known
  const out = Object.freeze(mergeStyles(s, DEFAULT_DATE_STYLE))
  ctx.dateStyles.set(s, out)
  return out
}

function compileCell(
  ctx: Ctx,
  row: number,
  column: number,
  cell: Cell,
  fallback: CellStyle | undefined,
): WorksheetCell | undefined {
  const spec: CellSpec = isSpec(cell) ? cell : { value: cell ?? null }
  let s = resolveStyle(ctx, spec.style) ?? fallback
  const value = spec.value
  const base = { row, column }
  let typed: { type: WorksheetCell['type']; rawValue: string }
  if (spec.error !== undefined) {
    typed = { type: 'e', rawValue: spec.error }
  } else if (value === null || value === undefined) {
    typed = { type: 'n', rawValue: '' }
  } else if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error(`document-kit/xlsx: ${cellAddress(row, column)} is not a finite number`)
    typed = { type: 'n', rawValue: String(value) }
  } else if (typeof value === 'boolean') {
    typed = { type: 'b', rawValue: value ? '1' : '0' }
  } else if (value instanceof Date) {
    typed = { type: 'n', rawValue: String(excelDate(value, ctx.date1904)) }
    s = withDateFormat(ctx, s)
  } else if (typeof value === 'string') {
    typed = spec.formula !== undefined ? { type: 'str', rawValue: value } : { type: 's', rawValue: String(sharedString(ctx, value)) }
  } else {
    const runs = value.map(richRun)
    const text = runs.map((r) => r.text).join('')
    typed =
      spec.formula !== undefined
        ? { type: 'str', rawValue: text }
        : { type: 's', rawValue: String(sharedString(ctx, text, runs)) }
  }
  const styleIndex = ctx.styles.xf(s)
  if (spec.formula === undefined && typed.rawValue === '' && styleIndex === 0) return undefined
  let formula: Partial<WorksheetCell> = {}
  if (spec.formula !== undefined) {
    ctx.formulas = true
    const text = spec.formula.replace(/^=/, '')
    const own = cellAddress(row, column)
    const ref = spec.array === true || (spec.array === undefined && spec.dynamic) ? own : spec.array
    formula = {
      formula: text,
      ...(ref !== undefined ? { formulaType: 'array' as const, formulaRef: ref } : {}),
      ...(spec.dynamic ? { dynamicArray: true as const } : {}),
    }
  }
  return {
    ...base,
    ...typed,
    ...(styleIndex !== 0 ? { styleIndex } : {}),
    ...formula,
  } as WorksheetCell
}

function protectionPassword(p: Password | undefined): { password?: ProtectionPassword } {
  if (p === undefined) return {}
  return { password: typeof p === 'string' ? { legacy: legacyPasswordHash(p) } : p }
}

function compileProtection(spec: true | ProtectionSpec): SheetProtection {
  const p = spec === true ? {} : spec
  const allow = p.allow ?? {}
  const out: Record<string, unknown> = { sheet: true, objects: true, scenarios: true, ...protectionPassword(p.password) }
  const locks: ReadonlyArray<keyof NonNullable<ProtectionSpec['allow']>> = [
    'formatCells',
    'formatColumns',
    'formatRows',
    'insertColumns',
    'insertRows',
    'insertHyperlinks',
    'deleteColumns',
    'deleteRows',
    'sort',
    'autoFilter',
    'pivotTables',
    'objects',
    'scenarios',
  ]
  for (const k of locks) if (allow[k]) out[k] = false
  if (allow.selectLockedCells === false) out['selectLockedCells'] = true
  if (allow.selectUnlockedCells === false) out['selectUnlockedCells'] = true
  return out as SheetProtection
}

function formulaValue(v: string | number | Date | undefined, ctx: Ctx): string | undefined {
  if (v === undefined) return undefined
  if (v instanceof Date) return String(excelDate(v, ctx.date1904))
  return String(v).replace(/^=/, '')
}

function compileValidation(v: ValidationSpec, ctx: Ctx): DataValidation {
  let formula1 = formulaValue(v.formula1, ctx)
  if (v.type === 'list') {
    if (v.values) {
      const list = v.values.map(String).join(',')
      if (list.length > 255) throw new Error('document-kit/xlsx: a list validation\'s items run past 255 characters; use a source range')
      formula1 = `"${list.replace(/"/g, '""')}"`
    } else if (v.source !== undefined) {
      formula1 = v.source.replace(/^=/, '')
    }
  }
  const formula2 = formulaValue(v.formula2, ctx)
  const operator = v.operator ?? (v.type !== 'list' && v.type !== 'custom' && formula1 !== undefined ? (formula2 !== undefined ? 'between' : undefined) : undefined)
  return {
    type: v.type,
    ranges: parseRanges(v.range),
    ...(operator !== undefined && operator !== 'between' ? { operator } : {}),
    ...(v.allowBlank !== false ? { allowBlank: true } : {}),
    ...(v.type === 'list' && v.dropdown === false ? { showDropDown: true } : {}),
    ...(v.prompt ? { showInputMessage: true, prompt: v.prompt.message } : {}),
    ...(v.prompt?.title !== undefined ? { promptTitle: v.prompt.title } : {}),
    showErrorMessage: true,
    ...(v.error ? { error: v.error.message } : {}),
    ...(v.error?.title !== undefined ? { errorTitle: v.error.title } : {}),
    ...(v.error?.style && v.error.style !== 'stop' ? { errorStyle: v.error.style } : {}),
    ...(formula1 !== undefined ? { formula1 } : {}),
    ...(formula2 !== undefined ? { formula2 } : {}),
  } as DataValidation
}

function compileConditional(c: ConditionalFormatSpec, ctx: Ctx, priority: { n: number }): ConditionalFormat {
  const rules: Array<CfRule> = c.rules.map((r): CfRule => {
    const p = ++priority.n
    switch (r.type) {
      case 'cellIs':
        return { type: 'cellIs', priority: p, operator: r.operator, formulas: r.values.map((v) => (typeof v === 'number' ? String(v) : v)), dxfId: ctx.styles.dxf(r.style) }
      case 'expression':
        return { type: 'expression', priority: p, formula: r.formula.replace(/^=/, ''), dxfId: ctx.styles.dxf(r.style) }
      case 'containsText':
      case 'notContainsText':
      case 'beginsWith':
      case 'endsWith': {
        const first = rangeAddress(parseRanges(c.range)[0]!).split(':')[0]!
        const needle = `"${r.text.replace(/"/g, '""')}"`
        const formula =
          r.type === 'containsText'
            ? `NOT(ISERROR(SEARCH(${needle},${first})))`
            : r.type === 'notContainsText'
              ? `ISERROR(SEARCH(${needle},${first}))`
              : r.type === 'beginsWith'
                ? `LEFT(${first},LEN(${needle}))=${needle}`
                : `RIGHT(${first},LEN(${needle}))=${needle}`
        return { type: r.type, priority: p, text: r.text, dxfId: ctx.styles.dxf(r.style), formula }
      }
      case 'duplicateValues':
      case 'uniqueValues':
        return { type: r.type, priority: p, dxfId: ctx.styles.dxf(r.style) }
      case 'top10':
        return { type: 'top10', priority: p, rank: r.rank, percent: r.percent ?? false, bottom: r.bottom ?? false, dxfId: ctx.styles.dxf(r.style) }
      case 'colorScale': {
        const colors = r.colors.map(normalizeColor)
        const stops: ReadonlyArray<Cfvo> =
          r.stops ?? (colors.length === 3 ? [{ type: 'min' }, { type: 'percentile', val: '50' }, { type: 'max' }] : [{ type: 'min' }, { type: 'max' }])
        return { type: 'colorScale', priority: p, cfvos: stops, colorsHex: colors }
      }
      case 'dataBar':
        return { type: 'dataBar', priority: p, cfvos: [{ type: 'min' }, { type: 'max' }], colorHex: normalizeColor(r.color) }
    }
  })
  return { ranges: parseRanges(c.range), rules }
}

// Merged ranges: a one-cell merge is nothing to merge and is left out; two that overlap are an error Excel would
// "repair" by dropping both, so the builder refuses them.
function mergesOf(spec: SheetSpec): Array<MergedRange> {
  const out: Array<MergedRange> = []
  for (const ref of spec.merges ?? []) {
    const m = parseRange(ref)
    if (m.startRow === m.endRow && m.startColumn === m.endColumn) continue
    const clash = out.find(
      (o) => o.startRow <= m.endRow && m.startRow <= o.endRow && o.startColumn <= m.endColumn && m.startColumn <= o.endColumn,
    )
    if (clash) {
      throw new Error(`document-kit/xlsx: on sheet "${spec.name}" the merges ${rangeAddress(clash)} and ${ref} overlap`)
    }
    out.push(m)
  }
  return out
}

// Column widths and row heights in points, for sizing what a drawing covers.
interface Grid {
  colPt(c: number): number
  rowPt(r: number): number
}

function anchorOf(p: Placement, grid: Grid, natural?: { width: number; height: number }): {
  anchor: SheetDrawingAnchor
  widthPt: number
  heightPt: number
  xPt: number
  yPt: number
} {
  const at = parseCell(p.at)
  const dx = p.offset?.x ?? 0
  const dy = p.offset?.y ?? 0
  let x = dx
  for (let c = 0; c < at.column; c++) x += grid.colPt(c)
  let y = dy
  for (let r = 0; r < at.row; r++) y += grid.rowPt(r)
  const from = {
    row: at.row,
    column: at.column,
    ...(dy !== 0 ? { rowOffsetPt: dy } : {}),
    ...(dx !== 0 ? { columnOffsetPt: dx } : {}),
  }
  if (p.to !== undefined) {
    const to = parseCell(p.to)
    let w = -dx
    for (let c = at.column; c <= to.column; c++) w += grid.colPt(c)
    let h = -dy
    for (let r = at.row; r <= to.row; r++) h += grid.rowPt(r)
    return {
      anchor: { from, to: { row: to.row + 1, column: to.column + 1 } },
      widthPt: Math.max(1, w),
      heightPt: Math.max(1, h),
      xPt: x,
      yPt: y,
    }
  }
  const width = p.width ?? natural?.width
  const height = p.height ?? natural?.height
  if (width === undefined || height === undefined) {
    throw new Error(`document-kit/xlsx: a drawing at ${p.at} needs a width and height, or a "to" cell`)
  }
  return { anchor: { from }, widthPt: width, heightPt: height, xPt: x, yPt: y }
}

function headerFooterText(v: string | HeaderFooterText | undefined): string | undefined {
  if (v === undefined) return undefined
  if (typeof v === 'string') return v
  return (v.left ? `&L${v.left}` : '') + (v.center ? `&C${v.center}` : '') + (v.right ? `&R${v.right}` : '')
}

function textBoxParagraphs(spec: TextBoxSpec): Array<SheetTextParagraph> {
  const base = spec.font
  const runOf = (r: TextRun | string): SheetRichRun => {
    const own = typeof r === 'string' ? { text: r } : r
    return richRun({
      ...(base?.name !== undefined ? { font: base.name } : {}),
      ...(base?.size !== undefined ? { size: base.size } : {}),
      ...(base?.color !== undefined ? { color: base.color } : {}),
      ...(base?.bold ? { bold: true } : {}),
      ...(base?.italic ? { italic: true } : {}),
      ...(base?.underline ? { underline: true } : {}),
      ...own,
    })
  }
  const paragraphs: ReadonlyArray<TextBoxParagraph> = typeof spec.text === 'string' ? spec.text.split('\n') : spec.text
  return paragraphs.map((p) => {
    if (typeof p === 'string') return { runs: p === '' ? [] : [runOf(p)], ...(spec.align ? { align: spec.align } : {}) }
    const align = p.align ?? spec.align
    return { runs: p.runs.map(runOf), ...(align ? { align } : {}) }
  })
}

function compileSheet(spec: SheetSpec, index: number, ctx: Ctx, names: Array<DefinedName>): Sheet {
  const cells = new Map<string, WorksheetCell>()
  const rowHeights: Array<RowHeight> = []
  const rowStyles: Array<{ row: number; styleIndex: number }> = []
  const hyperlinks: Array<HyperlinkRef> = []
  const columnStyleOf: Array<CellStyle | undefined> = []
  const columns: Array<{ min: number; max: number; widthChars: number; hidden?: boolean }> = []
  const columnStyles: Array<{ min: number; max: number; styleIndex: number }> = []

  ;(spec.columns ?? []).forEach((c, i) => {
    if (c === null || c === undefined) return
    const col = typeof c === 'number' ? { width: c } : c
    if (col.width !== undefined || col.hidden) {
      columns.push({ min: i + 1, max: i + 1, widthChars: col.width ?? 0, ...(col.hidden ? { hidden: true } : {}) })
    }
    const s = resolveStyle(ctx, col.style)
    columnStyleOf[i] = s
    if (s) columnStyles.push({ min: i + 1, max: i + 1, styleIndex: ctx.styles.xf(s) })
  })

  const put = (row: number, column: number, cell: Cell, rowStyle: CellStyle | undefined): void => {
    const compiled = compileCell(ctx, row, column, cell, rowStyle ?? columnStyleOf[column])
    const key = `${row}:${column}`
    if (compiled) cells.set(key, compiled)
    else cells.delete(key)
    if (isSpec(cell) && cell.link !== undefined) {
      const link = typeof cell.link === 'string' ? { url: cell.link } : cell.link
      const ref = cellAddress(row, column)
      if (link.url !== undefined) hyperlinks.push({ ref, target: link.url, ...(link.tooltip ? { tooltip: link.tooltip } : {}) })
      else if (link.location !== undefined) {
        hyperlinks.push({ ref, location: link.location, display: link.location, ...(link.tooltip ? { tooltip: link.tooltip } : {}) })
      }
    }
  }

  const start = (spec.startRow ?? 1) - 1
  ;(spec.rows ?? []).forEach((r, i) => {
    if (r === null || r === undefined) return
    const row = start + i
    const rowSpec: RowSpec = Array.isArray(r) ? { cells: r as ReadonlyArray<Cell> } : (r as RowSpec)
    const rowStyle = resolveStyle(ctx, rowSpec.style)
    if (rowStyle) rowStyles.push({ row, styleIndex: ctx.styles.xf(rowStyle) })
    if (rowSpec.height !== undefined || rowSpec.hidden) {
      rowHeights.push({
        row,
        heightPt: rowSpec.height ?? 0,
        customHeight: rowSpec.height !== undefined,
        ...(rowSpec.hidden ? { hidden: true } : {}),
      })
    }
    ;(rowSpec.cells ?? []).forEach((cell, column) => {
      if (cell === undefined) return
      put(row, column, cell, rowStyle)
    })
  })
  for (const [ref, cell] of Object.entries(spec.cells ?? {})) {
    const at = parseCell(ref)
    put(at.row, at.column, cell, undefined)
  }

  const cellList = [...cells.values()].sort((a, b) => a.row - b.row || a.column - b.column)
  let maxRow = -1
  let maxColumn = -1
  for (const c of cellList) {
    if (c.row > maxRow) maxRow = c.row
    if (c.column > maxColumn) maxColumn = c.column
  }

  // Sizes for anchoring drawings: the given widths, else the default column.
  const defaultColPt = ((spec.defaultColumnWidth ?? 8.43) * 7 + 5) * 0.75
  const colPt = (c: number): number => {
    const col = columns.find((x) => c + 1 >= x.min && c + 1 <= x.max)
    if (col?.hidden) return 0
    return col ? (col.widthChars * 7 + 5) * 0.75 : defaultColPt
  }
  const rowPt = (r: number): number => {
    const h = rowHeights.find((x) => x.row === r)
    if (h?.hidden) return 0
    return h?.customHeight ? h.heightPt : (spec.defaultRowHeight ?? 15)
  }
  const grid: Grid = { colPt, rowPt }

  const images: Array<SheetImageRef> = (spec.images ?? []).map((img) => {
    const info = imageInfo(img.data)
    const natural = info ? { width: info.width * POINTS_PER_PIXEL, height: info.height * POINTS_PER_PIXEL } : undefined
    const placed = anchorOf(img, grid, natural)
    return {
      resourceId: ctx.resources.put(img.data),
      widthPt: placed.widthPt,
      heightPt: placed.heightPt,
      xPt: placed.xPt,
      yPt: placed.yPt,
      anchor: placed.anchor,
      ...(img.name ? { name: img.name } : {}),
      ...(img.altText ? { altText: img.altText } : {}),
      ...(img.printed === false ? { screenOnly: true as const } : {}),
    }
  })

  const textBoxes: Array<SheetTextBox> = (spec.textBoxes ?? []).map((tb) => {
    const placed = anchorOf(tb, grid)
    const border = tb.border === undefined ? undefined : typeof tb.border === 'string' ? { color: tb.border } : tb.border
    const pad = tb.padding
    return {
      anchor: placed.anchor,
      xPt: placed.xPt,
      yPt: placed.yPt,
      widthPt: placed.widthPt,
      heightPt: placed.heightPt,
      paragraphs: textBoxParagraphs(tb),
      ...(tb.fill !== undefined ? { fillHex: normalizeColor(tb.fill) } : {}),
      ...(border ? { lineHex: normalizeColor(border.color), ...(border.width !== undefined ? { lineWidthPt: border.width } : {}) } : {}),
      ...(tb.verticalAlign ? { verticalAnchor: tb.verticalAlign } : {}),
      ...(pad
        ? {
            insetsPt: {
              ...(pad.left !== undefined ? { left: pad.left } : {}),
              ...(pad.top !== undefined ? { top: pad.top } : {}),
              ...(pad.right !== undefined ? { right: pad.right } : {}),
              ...(pad.bottom !== undefined ? { bottom: pad.bottom } : {}),
            },
          }
        : {}),
      ...(tb.wrap === false ? { wrap: false } : {}),
      ...(tb.name ? { name: tb.name } : {}),
      ...(tb.printed === false ? { screenOnly: true as const } : {}),
      ...(tb.locked === false ? { locked: false } : {}),
    }
  })

  const notes: Array<SheetComment> = (spec.notes ?? []).map((n) => noteOf(n, grid))

  const charts: Array<SheetChartRef> = (spec.charts ?? []).map((ch) => {
    const placed = anchorOf({ width: 480, height: 288, ...ch }, grid)
    const path = `xl/charts/builder${++ctx.chartCount}.xml`
    // Written once every sheet is compiled: a chart reads ranges anywhere in the workbook.
    ctx.pendingCharts.push({ path, spec: ch, sheetName: spec.name })
    return {
      chartPartPath: path,
      widthPt: placed.widthPt,
      heightPt: placed.heightPt,
      xPt: placed.xPt,
      yPt: placed.yPt,
      anchor: placed.anchor,
      ...(ch.printed === false ? { screenOnly: true as const } : {}),
    }
  })

  const tables: Array<ExcelTable> = (spec.tables ?? []).map((t, ti) => {
    const ref = parseRange(t.range)
    const names: Array<string> = []
    for (let c = ref.startColumn; c <= ref.endColumn; c++) {
      const given = t.columns?.[c - ref.startColumn]
      const cell = cells.get(`${ref.startRow}:${c}`)
      const text = cell?.type === 's' ? ctx.strings[Number(cell.rawValue)] : cell?.rawValue
      names.push(given ?? (text || `Column${c - ref.startColumn + 1}`))
    }
    const formulas = names.map((n) => t.formulas?.[n])
    const unknown = Object.keys(t.formulas ?? {}).filter((n) => !names.includes(n))
    if (unknown.length > 0) {
      throw new Error(`document-kit/xlsx: table ${t.range} has no column ${unknown.map((n) => `"${n}"`).join(', ')}`)
    }
    return {
      ref,
      ...(formulas.some((f) => f !== undefined) ? { calculatedColumnFormulas: formulas } : {}),
      name: t.name ?? `Table${index + 1}_${ti + 1}`,
      styleName: t.style ?? 'TableStyleMedium2',
      headerRowCount: 1,
      columns: names,
      showRowStripes: t.stripes !== false,
      showColumnStripes: false,
      showFirstColumn: false,
      showLastColumn: false,
      autoFilter: t.autoFilter !== false,
    }
  })

  const priority = { n: 0 }
  const conditionalFormats = (spec.conditionalFormats ?? []).map((c) => compileConditional(c, ctx, priority))
  const dataValidations = (spec.validations ?? []).map((v) => compileValidation(v, ctx))
  const merges = mergesOf(spec)

  const freeze = spec.freeze
  const pane =
    freeze === undefined
      ? undefined
      : typeof freeze === 'string'
        ? (() => {
            const at = parseCell(freeze)
            return { frozenRows: at.row, frozenCols: at.column }
          })()
        : { frozenRows: freeze.rows ?? 0, frozenCols: freeze.columns ?? 0 }

  const pr = spec.print ?? {}
  const quoted = quoteSheet(spec.name)
  if (pr.area !== undefined) {
    names.push({ name: '_xlnm.Print_Area', localSheetId: index, value: `${quoted}!${rangeAddress(parseRange(pr.area), true)}` })
  }
  if (pr.titleRows !== undefined || pr.titleColumns !== undefined) {
    const parts: Array<string> = []
    if (pr.titleColumns !== undefined) {
      const [a, b] = pr.titleColumns.replace(/\$/g, '').split(':')
      parts.push(`${quoted}!$${a}:$${b ?? a}`)
    }
    if (pr.titleRows !== undefined) {
      const [a, b] = pr.titleRows.replace(/\$/g, '').split(':')
      parts.push(`${quoted}!$${a}:$${b ?? a}`)
    }
    names.push({ name: '_xlnm.Print_Titles', localSheetId: index, value: parts.join(',') })
  }
  const paper = pr.paper === undefined ? undefined : typeof pr.paper === 'number' ? pr.paper : PAPER[pr.paper]
  const pageSetup: XlsxPageSetup = {
    ...(paper !== undefined ? { paperSize: paper } : {}),
    ...(pr.orientation ? { orientation: pr.orientation } : {}),
    ...(pr.scale !== undefined ? { scale: pr.scale } : {}),
    ...(pr.fitTo ? { fitToWidth: pr.fitTo.width ?? 1, fitToHeight: pr.fitTo.height ?? 1 } : {}),
  }
  const m = pr.margins
  const header = headerFooterText(pr.header)
  const footer = headerFooterText(pr.footer)
  const headerFooter: HeaderFooter | undefined =
    header !== undefined || footer !== undefined
      ? { ...(header !== undefined ? { oddHeader: header } : {}), ...(footer !== undefined ? { oddFooter: footer } : {}) }
      : undefined
  const printOptions = {
    ...(pr.gridLines !== undefined ? { gridLines: pr.gridLines } : {}),
    ...(pr.headings !== undefined ? { headings: pr.headings } : {}),
    ...(pr.center?.horizontal !== undefined ? { horizontalCentered: pr.center.horizontal } : {}),
    ...(pr.center?.vertical !== undefined ? { verticalCentered: pr.center.vertical } : {}),
  }

  const protection = spec.protection
  const protectedRanges: Array<ProtectedRange> =
    protection && protection !== true
      ? (protection.editableRanges ?? []).map((r) => ({ name: r.name, ranges: parseRanges(r.range), ...protectionPassword(r.password) }))
      : []

  const v = spec.view ?? {}
  const sheetView = {
    ...(v.zoom !== undefined ? { zoomScale: v.zoom } : {}),
    ...(v.mode ? { view: v.mode } : {}),
    ...(v.headings === false ? { showRowColHeaders: false } : {}),
    ...(v.zeros === false ? { showZeros: false } : {}),
    ...(v.selected ? { tabSelected: true } : {}),
    ...(v.topLeftCell ? { topLeftCell: v.topLeftCell } : {}),
    ...(v.activeCell ? { activeCell: v.activeCell, selection: v.activeCell } : {}),
  }

  const grid2: ParsedWorksheet = {
    cells: cellList,
    maxRow,
    maxColumn,
    columns,
    merges,
    rowHeights: rowHeights.sort((a, b) => a.row - b.row),
    ...(columnStyles.length > 0 ? { columnStyles } : {}),
    ...(rowStyles.length > 0 ? { rowStyles } : {}),
    ...(spec.defaultRowHeight !== undefined ? { defaultRowHeightPt: spec.defaultRowHeight, customDefaultRowHeight: true } : {}),
    ...(spec.defaultColumnWidth !== undefined ? { defaultColWidthChars: spec.defaultColumnWidth } : {}),
    ...(m
      ? {
          pageMargins: {
            leftInches: m.left ?? 0.7,
            rightInches: m.right ?? 0.7,
            topInches: m.top ?? 0.75,
            bottomInches: m.bottom ?? 0.75,
            headerInches: m.header ?? 0.3,
            footerInches: m.footer ?? 0.3,
          },
        }
      : {}),
    ...(Object.keys(pageSetup).length > 0 ? { pageSetup } : {}),
    ...(pr.fitTo ? { fitToPage: true } : {}),
    ...(Object.keys(printOptions).length > 0 ? { printOptions } : {}),
    ...(pr.breaks?.rows?.length ? { rowBreaks: [...pr.breaks.rows] } : {}),
    ...(pr.breaks?.columns?.length ? { colBreaks: [...pr.breaks.columns] } : {}),
    ...(headerFooter ? { headerFooter } : {}),
    ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
    ...(dataValidations.length > 0 ? { dataValidations } : {}),
    ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
    ...(tables.length > 0 ? { tables } : {}),
    ...(pane && (pane.frozenRows > 0 || pane.frozenCols > 0) ? { pane } : {}),
    ...(v.gridLines === false ? { showGridLines: false } : {}),
    ...(v.rightToLeft ? { rightToLeft: true } : {}),
    ...(Object.keys(sheetView).length > 0 ? { sheetView } : {}),
    ...(spec.tabColor !== undefined ? { tabColorHex: normalizeColor(spec.tabColor) } : {}),
    ...(protection ? { protection: compileProtection(protection) } : {}),
    ...(protectedRanges.length > 0 ? { protectedRanges } : {}),
  }

  return {
    name: spec.name,
    ...(spec.hidden ? { hidden: true } : {}),
    ...(spec.hidden === 'very' ? { veryHidden: true } : {}),
    grid: grid2,
    ...(charts.length > 0 ? { charts } : {}),
    ...(images.length > 0 ? { images } : {}),
    ...(textBoxes.length > 0 ? { textBoxes } : {}),
    ...(notes.length > 0 ? { comments: notes } : {}),
  }
}

// Excel's own note box: 144 × 79 pixels.
const NOTE_WIDTH_PT = 108
const NOTE_HEIGHT_PT = 59.25

/**
 * A note as the tree keeps it. Its box is anchored where Excel puts a new note — one column to the right of its cell,
 * 15 pixels in, from the row above (2 pixels down on the first row) — and runs over the columns and rows its size
 * covers on this sheet.
 */
function noteOf(n: NoteSpec, grid: Grid): SheetComment {
  const at = parseCell(n.at)
  const body = typeof n.text === 'string' ? [richRun(n.text)] : n.text.map(richRun)
  const text = body.map((r) => r.text).join('')
  const runs: Array<SheetRichRun> = n.author
    ? [
        { text: `${n.author}:`, bold: true, sizePt: 9, fontName: 'Tahoma' },
        ...(typeof n.text === 'string' ? [{ text: `\n${text}`, sizePt: 9, fontName: 'Tahoma' }] : [{ text: '\n', sizePt: 9, fontName: 'Tahoma' }, ...body]),
      ]
    : typeof n.text === 'string'
      ? [{ text, sizePt: 9, fontName: 'Tahoma' }]
      : body
  const px = (pt: number): number => Math.round(pt / POINTS_PER_PIXEL)
  const walk = (start: number, startOffPx: number, lengthPt: number, size: (i: number) => number): [number, number] => {
    let i = start
    let left = lengthPt + startOffPx * POINTS_PER_PIXEL
    while (left > size(i) && i < start + 16384) {
      left -= size(i)
      i++
    }
    return [i, px(left)]
  }
  const sum = (end: number, size: (i: number) => number): number => {
    let total = 0
    for (let i = 0; i < end; i++) total += size(i)
    return total
  }
  const leftCol = at.column + 1
  const topRow = Math.max(at.row - 1, 0)
  const topOff = at.row === 0 ? 2 : 10
  const [rightCol, rightOff] = walk(leftCol, 15, n.width ?? NOTE_WIDTH_PT, grid.colPt)
  const [bottomRow, bottomOff] = walk(topRow, topOff, n.height ?? NOTE_HEIGHT_PT, grid.rowPt)
  return {
    ref: cellAddress(at.row, at.column),
    ...(n.author ? { author: n.author } : {}),
    text,
    runs,
    threaded: false,
    anchor: [leftCol, 15, topRow, topOff, rightCol, rightOff, bottomRow, bottomOff],
    ...(n.shown
      ? {
          shown: {
            xPt: sum(leftCol, grid.colPt) + 15 * POINTS_PER_PIXEL,
            yPt: sum(topRow, grid.rowPt) + topOff * POINTS_PER_PIXEL,
            widthPt: n.width ?? NOTE_WIDTH_PT,
            heightPt: n.height ?? NOTE_HEIGHT_PT,
            cornerXPt: sum(at.column + 1, grid.colPt),
            cornerYPt: sum(at.row, grid.rowPt),
            fillHex: 'FFFFE1',
            lineHex: '000000',
            shadow: true,
          },
        }
      : {}),
  }
}

// What a range of the compiled workbook holds: numbers as numbers, text as text, a formula with no value given as a
// gap. The first cell's number format comes too (a date axis takes it).
function rangeReader(sheets: ReadonlyArray<Sheet>, ctx: Ctx): (sheet: string, range: string) => RangeData {
  const index = new Map<string, Map<string, WorksheetCell>>()
  return (sheetName, range) => {
    const found = sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase())
    if (!found) throw new Error(`document-kit/xlsx: a chart reads from a sheet "${sheetName}" the workbook has not got`)
    let cells = index.get(found.name)
    if (!cells) {
      cells = new Map(found.grid.cells.map((c) => [`${c.row}:${c.column}`, c]))
      index.set(found.name, cells)
    }
    const box = parseRange(range.replace(/\$/g, ''))
    const values: Array<number | string | null> = []
    let formatCode: string | undefined
    const styles = ctx.styles.styles
    for (let r = box.startRow; r <= box.endRow; r++) {
      for (let c = box.startColumn; c <= box.endColumn; c++) {
        const cell = cells.get(`${r}:${c}`)
        if (formatCode === undefined && cell?.styleIndex !== undefined) {
          const id = styles.cellXfs[cell.styleIndex]?.numFmtId
          if (id !== undefined && id !== 0) formatCode = styles.numFmts.get(id) ?? (id === 14 ? 'm/d/yyyy' : undefined)
        }
        if (!cell || cell.rawValue === '') values.push(null)
        else if (cell.type === 'n') values.push(Number(cell.rawValue))
        else if (cell.type === 's') values.push(ctx.strings[Number(cell.rawValue)] ?? '')
        else if (cell.type === 'b') values.push(cell.rawValue === '1' ? 'TRUE' : 'FALSE')
        else if (cell.type === 'e') values.push(null)
        else values.push(cell.rawValue)
      }
    }
    return { values, ...(formatCode !== undefined ? { formatCode } : {}) }
  }
}

/**
 * The kit's spreadsheet tree for a workbook description — what {@link writeWorkbook} writes. For a caller that wants
 * to change something the description cannot say before writing it with `writeXlsx`.
 */
export function toSheetDoc(spec: WorkbookSpec): SheetDoc {
  const book = workbook(spec)
  const theme = book.theme === false ? undefined : (book.theme ?? {})
  const bodyFont: XlsxFont = {
    name: book.font?.name ?? theme?.minorFont ?? 'Calibri',
    sizePt: book.font?.size ?? 11,
    ...(book.font?.color !== undefined ? { colorHex: normalizeColor(book.font.color) } : {}),
    family: 2,
  }
  const ctx: Ctx = {
    styles: new StyleTable(bodyFont),
    roles: book.styles ?? {},
    strings: [],
    stringIds: new Map(),
    runs: [],
    resources: new ResourceStore(),
    chartParts: new Map(),
    date1904: book.date1904 ?? false,
    pendingCharts: [],
    chartCount: 0,
    formulas: false,
    dateStyles: new WeakMap(),
  }
  const definedNames: Array<DefinedName> = []
  let pivotId = 0
  const sheets = book.sheets.map((s, i) => {
    if (!s.pivot) return compileSheet(s, i, ctx, definedNames)
    const numFmtId = s.pivot.numFmt ? ctx.styles.formatId(s.pivot.numFmt) : 0
    const { spec: output, parts } = preparePivot(s, book.sheets, ++pivotId, numFmtId)
    return { ...compileSheet(output, i, ctx, definedNames), pivotParts: parts }
  })
  if (ctx.pendingCharts.length > 0) {
    const read = rangeReader(sheets, ctx)
    for (const c of ctx.pendingCharts) ctx.chartParts.set(c.path, chartXml(c.spec, { sheetName: c.sheetName, read }))
  }
  for (const n of book.names ?? []) {
    const local = n.sheet !== undefined ? book.sheets.findIndex((s) => s.name === n.sheet) : -1
    if (n.sheet !== undefined && local < 0) throw new Error(`document-kit/xlsx: the name "${n.name}" is for a sheet "${n.sheet}" there is none of`)
    definedNames.push({ name: n.name, value: n.value.replace(/^=/, ''), ...(local >= 0 ? { localSheetId: local } : {}) })
  }
  const active =
    typeof book.activeSheet === 'string' ? book.sheets.findIndex((s) => s.name === book.activeSheet) : (book.activeSheet ?? 0)
  const props = book.properties
  const recalc = book.recalculateOnOpen ?? ctx.formulas
  const sheetsWithTab = sheets.map((s, i) =>
    i === active && !s.grid.sheetView?.tabSelected ? { ...s, grid: { ...s.grid, sheetView: { ...s.grid.sheetView, tabSelected: true } } } : s,
  )
  return {
    kind: 'sheet',
    sheets: sheetsWithTab,
    styles: ctx.styles.styles,
    sharedStrings: ctx.strings,
    ...(ctx.runs.some((r) => r !== undefined) ? { sharedStringRuns: Array.from({ length: ctx.strings.length }, (_, i) => ctx.runs[i]) } : {}),
    definedNames,
    date1904: ctx.date1904,
    resources: ctx.resources,
    ...(ctx.chartParts.size > 0 ? { chartParts: ctx.chartParts } : {}),
    ...(theme ? { themePart: new TextEncoder().encode(themeXml(theme)) } : {}),
    ...(props
      ? {
          info: {
            ...(props.title ? { title: props.title } : {}),
            ...(props.author ? { author: props.author } : {}),
            ...(props.subject ? { subject: props.subject } : {}),
            ...(props.keywords ? { keywords: props.keywords } : {}),
            ...(props.created ? { creationDate: props.created } : {}),
            ...(props.modified ? { modificationDate: props.modified } : {}),
          },
        }
      : {}),
    ...(props && (props.company || props.manager || props.application)
      ? {
          appProperties: {
            ...(props.application ? { application: props.application } : {}),
            ...(props.company ? { company: props.company } : {}),
            ...(props.manager ? { manager: props.manager } : {}),
          },
        }
      : {}),
    ...(recalc ? { calcProperties: { fullCalcOnLoad: true } } : {}),
    ...(active > 0 ? { activeTab: active } : {}),
    ...(book.protection
      ? {
          workbookProtection: {
            ...(book.protection.structure !== false ? { lockStructure: true } : {}),
            ...(book.protection.windows ? { lockWindows: true } : {}),
            ...protectionPassword(book.protection.password),
          },
        }
      : {}),
  }
}

/** Write a workbook description as an `.xlsx`: its bytes, and anything the writer could not write (`losses`). */
export function writeWorkbook(spec: WorkbookSpec): WriteResult {
  return writeXlsx(toSheetDoc(spec))
}
