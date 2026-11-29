/** A1 references: the builder's way of naming cells, ranges and columns. Rows and columns are 0-based inside. */
import type { MergedRange } from '../ream/core/spreadsheet-model'

/** A cell's 0-based row and column. */
export interface CellPosition {
  readonly row: number
  readonly column: number
}

/** The column letters of a 0-based column (`0` → `A`, `27` → `AB`). */
export function columnLetters(column: number): string {
  let n = column + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

/** A1 form of a 0-based cell position. */
export function cellAddress(row: number, column: number): string {
  return `${columnLetters(column)}${row + 1}`
}

/** The 0-based position of an A1 reference (`$` signs allowed). Throws on anything else. */
export function parseCell(ref: string): CellPosition {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref.trim())
  if (!m) throw new Error(`document-kit/xlsx: "${ref}" is not a cell reference`)
  let column = 0
  for (const ch of m[1]!.toUpperCase()) column = column * 26 + (ch.charCodeAt(0) - 64)
  return { row: Number(m[2]) - 1, column: column - 1 }
}

/** The 0-based box of an A1 range (`B2:D9`, or one cell). Throws on anything else. */
export function parseRange(ref: string): MergedRange {
  const [a, b] = ref.trim().split(':')
  const start = parseCell(a!)
  const end = b !== undefined ? parseCell(b) : start
  return {
    startRow: Math.min(start.row, end.row),
    startColumn: Math.min(start.column, end.column),
    endRow: Math.max(start.row, end.row),
    endColumn: Math.max(start.column, end.column),
  }
}

/** Several ranges separated by spaces or commas (`'A1:A9 C1:C9'`). */
export function parseRanges(ref: string): Array<MergedRange> {
  return ref
    .split(/[\s,]+/)
    .filter((t) => t !== '')
    .map(parseRange)
}

/** A1 form of a box (one cell drops the `:`). With `absolute`, every part takes a `$`. */
export function rangeAddress(r: MergedRange, absolute = false): string {
  const d = absolute ? '$' : ''
  const a = `${d}${columnLetters(r.startColumn)}${d}${r.startRow + 1}`
  if (r.startRow === r.endRow && r.startColumn === r.endColumn) return a
  return `${a}:${d}${columnLetters(r.endColumn)}${d}${r.endRow + 1}`
}

/** A sheet name as a formula writes it: quoted when it is not a plain word. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`
}
