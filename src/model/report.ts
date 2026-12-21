import { plainText } from './inline'
import { pageBox, type PageBox } from './page'
import { tableGrid } from './table'
import { resolveTheme } from './theme'
import type { Block, Document, Section, TableBlock } from './types'

/** A section master carries paper, margins, page numbering and running matter. */
export type PageMaster = Omit<Section, 'body'>
export type ReportPart = { master: string; body: readonly Block[] }

export function reportSections(masters: Readonly<Record<string, PageMaster>>, parts: readonly ReportPart[]): Section[] {
  return parts.map(({ master, body }) => {
    if (!Object.hasOwn(masters, master)) throw new Error('Unknown page master: ' + master)
    // A divider or full-page plate must not inherit the previous section's furniture.
    return { header: [], footer: [], ...masters[master], body }
  })
}

export interface ReportTableOptions {
  /** Fraction of the printable height below which an entire table should stay together. */
  keepFraction?: number
  /** Minimum group of body rows to keep at the start and end of a long table. */
  edgeRows?: number
  /** Width of a string in points. The default estimates from character count. */
  measure?: (value: string, size: number, header: boolean) => number
}

/** Plan a text table before layout. Respect authored flags and leave complex grids to the writer. */
export function fitReportTable(table: TableBlock, box: Pick<PageBox, 'contentWidth' | 'contentHeight'>,
  options: ReportTableOptions = {}): TableBlock {
  const { edgeRows = 2, keepFraction = 0.6, measure = (s: string, pt: number, header: boolean) => s.length * pt * (header ? 0.61 : 0.57) } = options
  if (!(keepFraction >= 0 && keepFraction <= 1 && Number.isInteger(edgeRows) && edgeRows > 0))
    throw new Error('Invalid report table pagination options')
  const width = box.contentWidth * (table.width ?? 100) / 100
  const { columns, cells } = tableGrid(table)
  if (!columns || !table.rows.length || table.autoFit || cells.some(({ cell, colSpan, rowSpan }) =>
    colSpan > 1 || rowSpan > 1 || cell.blocks || cell.textDirection)) return table
  const weights = table.columnWidths ?? Array<number>(columns).fill(1)
  const total = weights.reduce((a, b) => a + b, 0)
  if (!(width > 0 && box.contentHeight > 0 && total > 0) || weights.some(w => !(w > 0)))
    throw new Error('Invalid report table dimensions')
  const widths = weights.map(w => w * width / total)
  const need = widths.map(() => 0)
  const size = table.size ?? 10.5
  const pad = table.cellPadding
  const across = (pad?.left ?? 9) + (pad?.right ?? 9)
  const down = (pad?.top ?? 7) + (pad?.bottom ?? 7)
  const line = table.line
  const leading = typeof line === 'object' ? ('exact' in line ? line.exact : Math.max(size, line.atLeast)) : size * (line ?? 1.22)
  const texts = cells.map(({ row, column, cell }) => {
    const header = table.rows[row]!.role === 'header'
    const content = plainText(cell.content)
    for (const word of content.split(/\s+/)) need[column] = Math.max(need[column]!, measure(word, size, header) + across)
    return { row, column, header, content }
  })
  const spare = widths.map((w, i) => Math.max(0, w - need[i]!))
  const available = spare.reduce((a, b) => a + b, 0)
  const missing = widths.reduce((sum, w, i) => sum + Math.max(0, need[i]! - w), 0)
  const fitted = missing > 0 && available >= missing
    ? widths.map((w, i) => Math.max(w, need[i]!) - spare[i]! * missing / available) : widths
  const heights = table.rows.map(r => r.height ?? 0)
  for (const { row, column, header, content } of texts) {
    const space = Math.max(1, fitted[column]! - across)
    const lines = content.split('\n').reduce((n, s) => n + Math.max(1, Math.ceil(measure(s, size, header) / space)), 0)
    heights[row] = Math.max(heights[row]!, lines * leading + down)
  }
  const keepTogether = table.keepTogether ?? heights.reduce((a, b) => a + b, 0) <= keepFraction * box.contentHeight
  const first = table.rows.findIndex(row => row.role !== 'header')
  const last = table.rows.length - 1
  const rows = table.rows.map((row, i) => ({
    ...row,
    cantSplit: row.cantSplit ?? table.cantSplit ?? true,
    keepWithNext: row.keepWithNext ?? (i < last && (keepTogether || i < first + edgeRows - 1 || i > last - edgeRows)),
  }))
  return { ...table, rows, keepTogether, columnWidths: fitted, repeatHeader: table.repeatHeader ?? true }
}

/** Opt in on report bodies only. Keep headers, nested grids and intentionally positioned artwork intact. */
export function fitReportTables(doc: Document, options?: ReportTableOptions): Document {
  const theme = resolveTheme(doc.theme)
  return { ...doc, sections: doc.sections.map(section => {
    const box = pageBox(section.page, theme)
    return { ...section, body: section.body.map(b => b.type === 'table' ? fitReportTable(b, box, options) : b) }
  }) }
}
