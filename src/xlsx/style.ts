/**
 * Cell styles as plain data, and the table they are written into. A style is an immutable value; the workbook keeps
 * one `<xf>` per distinct look, found by a canonical key (as XlsxWriter does), so the same style given to a thousand
 * cells is one entry in `styles.xml`. Fonts, fills, borders and number formats are shared the same way.
 */
import type {
  Dxf,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxBorderStyleName,
  XlsxCellAlignment,
  XlsxCellXf,
  XlsxFill,
  XlsxFont,
  XlsxHorizontalAlign,
  XlsxNamedCellStyle,
  XlsxStyles,
  XlsxVerticalAlign,
} from '../ream/core/spreadsheet-model'

/** A colour: six hex digits, with or without a leading `#` (`'1F4E79'`, `'#1f4e79'`). */
export type Color = string

/** A font. Sizes are points. */
export interface FontStyle {
  readonly name?: string
  readonly size?: number
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting'
  readonly strike?: boolean
  readonly color?: Color
  readonly vertAlign?: 'superscript' | 'subscript'
}

/** A fill: a colour (solid), or a pattern with a foreground and background colour. */
export type FillStyle =
  | Color
  | {
      readonly pattern?: 'solid' | 'gray125' | 'gray0625' | 'darkGray' | 'mediumGray' | 'lightGray' | 'none'
      readonly color?: Color
      readonly background?: Color
    }

/** A border line style, Excel's names. */
export type BorderLine = XlsxBorderStyleName

/** One edge: a line style alone (black), or a style and colour. */
export type BorderEdge = BorderLine | { readonly style: BorderLine; readonly color?: Color }

/** The edges of a cell. `all` sets the four sides at once; a side given on its own wins over it. */
export interface BorderStyle {
  readonly all?: BorderEdge
  readonly top?: BorderEdge
  readonly right?: BorderEdge
  readonly bottom?: BorderEdge
  readonly left?: BorderEdge
  readonly diagonal?: BorderEdge
  readonly diagonalUp?: boolean
  readonly diagonalDown?: boolean
}

/** How text sits in the cell. `rotation` is degrees (-90 to 90) or 255 for stacked text. */
export interface AlignmentStyle {
  readonly horizontal?: XlsxHorizontalAlign
  readonly vertical?: XlsxVerticalAlign
  readonly wrap?: boolean
  readonly indent?: number
  readonly rotation?: number
  readonly shrink?: boolean
}

/** On a protected sheet: a locked cell cannot be changed, a hidden cell's formula is not shown. */
export interface ProtectionStyle {
  readonly locked?: boolean
  readonly hidden?: boolean
}

/**
 * The look of a cell, as plain data. Every part is optional; a part left out is Excel's default (Calibri 11 or the
 * workbook's body font, no fill, no border, General). `numFmt` is a format code (`'0.00'`, `'yyyy-mm-dd'`, `'@'`).
 * `name` makes the style a named cell style, listed in Excel's Cell Styles gallery.
 */
export interface CellStyle {
  readonly font?: FontStyle
  readonly fill?: FillStyle
  readonly border?: BorderStyle
  readonly alignment?: AlignmentStyle
  readonly numFmt?: string
  readonly protection?: ProtectionStyle
  readonly name?: string
}

/**
 * A style over another, without changing either: the later style's parts win, part by part (a font's bold over a
 * base font's size and name). The non-destructive way to make a one-off variation of a role — "value, but red".
 */
export function mergeStyles(...styles: ReadonlyArray<CellStyle | undefined>): CellStyle {
  let out: Record<string, unknown> = {}
  for (const style of styles) {
    if (!style) continue
    out = mergePlain(out, style as unknown as Record<string, unknown>)
  }
  return out as CellStyle
}

function mergePlain(base: Record<string, unknown>, over: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = { ...base }
  for (const [key, value] of Object.entries(over)) {
    if (value === undefined) continue
    const prev = out[key]
    out[key] = isPlain(prev) && isPlain(value) ? mergePlain(prev, value) : value
  }
  return out
}

function isPlain(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v)
}

// Excel's built-in number formats (§18.8.30): a code that is one of these is written by its id.
const BUILTIN_FORMATS: ReadonlyMap<string, number> = new Map([
  ['General', 0],
  ['0', 1],
  ['0.00', 2],
  ['#,##0', 3],
  ['#,##0.00', 4],
  ['0%', 9],
  ['0.00%', 10],
  ['0.00E+00', 11],
  ['# ?/?', 12],
  ['# ??/??', 13],
  ['mm-dd-yy', 14],
  ['d-mmm-yy', 15],
  ['d-mmm', 16],
  ['mmm-yy', 17],
  ['h:mm AM/PM', 18],
  ['h:mm:ss AM/PM', 19],
  ['h:mm', 20],
  ['h:mm:ss', 21],
  ['m/d/yy h:mm', 22],
  ['#,##0 ;(#,##0)', 37],
  ['#,##0 ;[Red](#,##0)', 38],
  ['#,##0.00;(#,##0.00)', 39],
  ['#,##0.00;[Red](#,##0.00)', 40],
  ['mm:ss', 45],
  ['[h]:mm:ss', 46],
  ['mmss.0', 47],
  ['##0.0E+0', 48],
  ['@', 49],
])

/** A colour as the file writes it: six upper-case hex digits. */
export function normalizeColor(color: Color): string {
  const hex = color.replace(/^#/, '').toUpperCase()
  if (/^[0-9A-F]{8}$/.test(hex)) return hex.slice(2)
  if (!/^[0-9A-F]{6}$/.test(hex)) throw new Error(`document-kit/xlsx: "${color}" is not a six-digit hex colour`)
  return hex
}

function stableKey(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(stableKey).join(',')}]`
  if (isPlain(value)) {
    return `{${Object.keys(value)
      .filter((k) => value[k] !== undefined)
      .sort()
      .map((k) => `${JSON.stringify(k)}:${stableKey(value[k])}`)
      .join(',')}}`
  }
  return JSON.stringify(value)
}

function fontOf(font: FontStyle, base: XlsxFont): XlsxFont {
  const underline = font.underline
  const merged: Record<string, unknown> = {
    ...base,
    ...(font.name !== undefined ? { name: font.name } : {}),
    ...(font.size !== undefined ? { sizePt: font.size } : {}),
    ...(font.bold !== undefined ? { bold: font.bold } : {}),
    ...(font.italic !== undefined ? { italic: font.italic } : {}),
    ...(font.strike !== undefined ? { strike: font.strike } : {}),
    ...(font.color !== undefined ? { colorHex: normalizeColor(font.color) } : {}),
    ...(font.vertAlign !== undefined ? { vertAlign: font.vertAlign } : {}),
  }
  if (underline !== undefined) {
    merged['underline'] = underline !== false
    if (typeof underline === 'string' && underline !== 'single') merged['underlineStyle'] = underline
    else delete merged['underlineStyle']
  }
  for (const k of ['bold', 'italic', 'strike', 'underline']) if (merged[k] === false) delete merged[k]
  return merged as XlsxFont
}

function fillOf(fill: FillStyle): XlsxFill {
  if (typeof fill === 'string') return { patternType: 'solid', fgColorHex: normalizeColor(fill) }
  const pattern = fill.pattern ?? (fill.color !== undefined ? 'solid' : 'none')
  return {
    patternType: pattern,
    ...(fill.color !== undefined ? { fgColorHex: normalizeColor(fill.color) } : {}),
    ...(fill.background !== undefined ? { bgColorHex: normalizeColor(fill.background) } : {}),
  }
}

function edgeOf(edge: BorderEdge | undefined): XlsxBorderEdge | undefined {
  if (edge === undefined) return undefined
  if (typeof edge === 'string') return edge === 'none' ? undefined : { style: edge, colorHex: '000000' }
  if (edge.style === 'none') return undefined
  return { style: edge.style, colorHex: edge.color !== undefined ? normalizeColor(edge.color) : '000000' }
}

function borderOf(border: BorderStyle): XlsxBorder {
  const side = (s: BorderEdge | undefined): XlsxBorderEdge | undefined => edgeOf(s ?? border.all)
  const top = side(border.top)
  const right = side(border.right)
  const bottom = side(border.bottom)
  const left = side(border.left)
  const diagonal = edgeOf(border.diagonal)
  return {
    ...(left ? { left } : {}),
    ...(right ? { right } : {}),
    ...(top ? { top } : {}),
    ...(bottom ? { bottom } : {}),
    ...(diagonal ? { diagonal } : {}),
    ...(diagonal && border.diagonalUp ? { diagonalUp: true } : {}),
    ...(diagonal && border.diagonalDown ? { diagonalDown: true } : {}),
  }
}

function alignmentOf(a: AlignmentStyle): XlsxCellAlignment | undefined {
  const rotation = a.rotation === undefined ? undefined : a.rotation < 0 ? 90 - a.rotation : a.rotation
  const out = {
    ...(a.horizontal !== undefined ? { horizontal: a.horizontal } : {}),
    ...(a.vertical !== undefined ? { vertical: a.vertical } : {}),
    ...(a.wrap ? { wrapText: true } : {}),
    ...(a.indent !== undefined && a.indent > 0 ? { indent: a.indent } : {}),
    ...(rotation !== undefined && rotation !== 0 ? { textRotation: rotation } : {}),
    ...(a.shrink ? { shrinkToFit: true } : {}),
  }
  return Object.keys(out).length > 0 ? out : undefined
}

/**
 * The workbook's style table, filled as cells ask for styles. Not part of the public API: a builder makes one per
 * workbook and reads {@link StyleTable.styles} when it is done.
 */
export class StyleTable {
  private readonly fonts: Array<XlsxFont> = []
  private readonly fills: Array<XlsxFill> = [{ patternType: 'none' }, { patternType: 'gray125' }]
  private readonly borders: Array<XlsxBorder> = []
  private readonly numFmts = new Map<number, string>()
  private readonly cellXfs: Array<XlsxCellXf> = []
  private readonly cellStyleXfs: Array<XlsxCellXf> = []
  private readonly namedStyles: Array<XlsxNamedCellStyle> = []
  private readonly dxfs: Array<Dxf> = []
  private readonly fontIds = new Map<string, number>()
  private readonly fillIds = new Map<string, number>()
  private readonly borderIds = new Map<string, number>()
  private readonly formatIds = new Map<string, number>()
  private readonly xfIds = new Map<string, number>()
  private readonly styleXfIds = new Map<string, number>()
  private readonly dxfIds = new Map<string, number>()
  private readonly cache = new WeakMap<CellStyle, number>()

  /** @param baseFont The workbook's body font: font 0, which every style starts from. */
  constructor(private readonly baseFont: XlsxFont) {
    this.intern(this.fonts, this.fontIds, baseFont)
    this.intern(this.borders, this.borderIds, {})
    this.fillIds.set(stableKey(this.fills[0]), 0)
    this.fillIds.set(stableKey(this.fills[1]), 1)
    const normal = { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }
    this.cellXfs.push(normal)
    this.xfIds.set(stableKey(normal), 0)
    this.cellStyleXfs.push(normal)
    this.styleXfIds.set('Normal', 0)
    this.namedStyles.push({ name: 'Normal', xfId: 0, builtinId: 0 })
  }

  private intern<T>(list: Array<T>, ids: Map<string, number>, value: T): number {
    const key = stableKey(value)
    const found = ids.get(key)
    if (found !== undefined) return found
    list.push(value)
    ids.set(key, list.length - 1)
    return list.length - 1
  }

  /** The number-format id of a format code: a built-in one's own id, else a custom id from 164. */
  formatId(code: string): number {
    const builtin = BUILTIN_FORMATS.get(code)
    if (builtin !== undefined) return builtin
    const found = this.formatIds.get(code)
    if (found !== undefined) return found
    const id = 164 + this.formatIds.size
    this.formatIds.set(code, id)
    this.numFmts.set(id, code)
    return id
  }

  private xfOf(style: CellStyle): XlsxCellXf {
    const fontId = style.font ? this.intern(this.fonts, this.fontIds, fontOf(style.font, this.baseFont)) : 0
    const fillId = style.fill !== undefined ? this.intern(this.fills, this.fillIds, fillOf(style.fill)) : 0
    const borderId = style.border ? this.intern(this.borders, this.borderIds, borderOf(style.border)) : 0
    const numFmtId = style.numFmt !== undefined ? this.formatId(style.numFmt) : 0
    const alignment = style.alignment ? alignmentOf(style.alignment) : undefined
    const p = style.protection
    const protection =
      p && (p.locked !== undefined || p.hidden !== undefined)
        ? { ...(p.locked !== undefined ? { locked: p.locked } : {}), ...(p.hidden !== undefined ? { hidden: p.hidden } : {}) }
        : undefined
    return {
      numFmtId,
      fontId,
      fillId,
      borderId,
      ...(numFmtId !== 0 ? { applyNumberFormat: true } : {}),
      ...(fontId !== 0 ? { applyFont: true } : {}),
      ...(fillId !== 0 ? { applyFill: true } : {}),
      ...(borderId !== 0 ? { applyBorder: true } : {}),
      ...(alignment ? { applyAlignment: true, alignment } : {}),
      ...(protection ? { applyProtection: true, protection } : {}),
    }
  }

  /** The `cellXfs` index of a style (0 for none), adding it the first time it is seen. */
  xf(style: CellStyle | undefined): number {
    if (!style) return 0
    const cached = this.cache.get(style)
    if (cached !== undefined) return cached
    const xf = this.xfOf(style)
    let withName: XlsxCellXf = xf
    if (style.name !== undefined && style.name !== 'Normal') {
      let styleXf = this.styleXfIds.get(style.name)
      if (styleXf === undefined) {
        this.cellStyleXfs.push(xf)
        styleXf = this.cellStyleXfs.length - 1
        this.styleXfIds.set(style.name, styleXf)
        this.namedStyles.push({ name: style.name, xfId: styleXf })
      }
      withName = { ...xf, xfId: styleXf }
    }
    const id = this.intern(this.cellXfs, this.xfIds, withName)
    if (Object.isFrozen(style)) this.cache.set(style, id)
    return id
  }

  /** The `dxfs` index of a conditional format's look: its font, fill, border and number format. */
  dxf(style: CellStyle): number {
    const font = style.font ? fontOf(style.font, {}) : undefined
    const fill = style.fill !== undefined ? dxfFill(style.fill) : undefined
    const border = style.border ? borderOf(style.border) : undefined
    const dxf: Dxf = {
      ...(font && Object.keys(font).length > 0 ? { font } : {}),
      ...(fill ? { fill } : {}),
      ...(border && Object.keys(border).length > 0 ? { border } : {}),
      ...(style.numFmt !== undefined ? { numberFormat: style.numFmt } : {}),
    }
    return this.intern(this.dxfs, this.dxfIds, dxf)
  }

  /** The finished table. */
  get styles(): XlsxStyles {
    const named = this.namedStyles.length > 1
    return {
      numFmts: new Map(this.numFmts),
      fonts: [...this.fonts],
      fills: [...this.fills],
      borders: [...this.borders],
      cellXfs: [...this.cellXfs],
      ...(named ? { cellStyleXfs: [...this.cellStyleXfs], cellStyles: [...this.namedStyles] } : {}),
      ...(this.dxfs.length > 0 ? { dxfs: [...this.dxfs] } : {}),
    }
  }
}

// A differential solid fill paints with its BACKGROUND colour (§18.8.32), the way Excel writes one.
function dxfFill(fill: FillStyle): XlsxFill {
  if (typeof fill === 'string') return { patternType: 'solid', bgColorHex: normalizeColor(fill) }
  const f = fillOf(fill)
  return f.patternType === 'solid' && f.fgColorHex && !f.bgColorHex
    ? { patternType: 'solid', bgColorHex: f.fgColorHex }
    : f
}
