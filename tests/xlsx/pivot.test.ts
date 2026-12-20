import { describe, expect, it } from 'vitest'
import { readXlsx, toSheetDoc, writeWorkbook, writeXlsx, type PivotSpec, type SheetSpec } from '../../src/xlsx'
import { partText } from './helpers'

const records: SheetSpec = {
  name: 'Logs & readings',
  rows: [
    ['Date code', 'Run', 'Site', 'Checked', 'Length'],
    [1, 'A', 'West', true, 2],
    [1, 'A', 'East', false, 0],
    { cells: [1, 'A', 'West', true, { value: 4, style: { numFmt: '0.00' } }] },
    [2, 'A', 'West', false, 7],
    [2, 'B', 'West', true, null],
    [2, 'B', 'E<" &', true, 1],
  ],
}

const pivot: PivotSpec = {
  source: records.name,
  rows: ['Date code', 'Run'],
  columns: ['Site', 'Checked'],
  value: 'Length',
  aggregate: 'sum',
  numFmt: '0.00" m"',
  caption: 'Total < "wave" & length',
}
const result = { name: 'Summary', pivot }
const book = { sheets: [result, records] }

describe('native pivot sheets', () => {
  it('wires every part, with the worksheet, table and workbook pointing to one cache', () => {
    const { bytes, losses } = writeWorkbook(book)
    expect(losses).toEqual([])
    expect(bytes).toEqual(writeXlsx(toSheetDoc(book)).bytes)
    const xml = (path: string) => partText(bytes, 'xl/' + path)
    expect(xml('workbook.xml')).toContain('<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>')
    expect(xml('_rels/workbook.xml.rels')).toMatch(/Id="rIdCache1".*Target="pivotCache\/pivotCacheDefinition1.xml"/)
    expect(xml('worksheets/_rels/sheet1.xml.rels')).toContain('Target="../pivotTables/pivotTable1.xml"')
    expect(xml('pivotTables/_rels/pivotTable1.xml.rels')).toContain('Target="../pivotCache/pivotCacheDefinition1.xml"')
    expect(xml('pivotCache/_rels/pivotCacheDefinition1.xml.rels')).toContain('Target="pivotCacheRecords1.xml"')
    const cache = xml('pivotCache/pivotCacheDefinition1.xml')
    expect(cache).toContain('<worksheetSource ref="A1:E7" sheet="Logs &amp; readings"/>')
    expect(cache).toContain('<s v="E&lt;&quot; &amp;"/>')
    expect(cache).toContain('<b v="1"/><b v="0"/>')
    expect(cache).toContain('<m/>')
    const entries = xml('pivotCache/pivotCacheRecords1.xml')
    expect(entries).toContain('count="6"')
    expect(entries).toContain('<r><x v="0"/><x v="0"/><x v="0"/><x v="0"/><x v="2"/></r>')
    const table = xml('pivotTables/pivotTable1.xml')
    expect(table).toContain('rowGrandTotals="0" colGrandTotals="0"')
    expect(table).toContain('firstDataRow="3" firstDataCol="2"')
    expect(table).toContain('<rowItems count="3">')
    expect(table).toContain('<colItems count="4">')
    expect(table).toContain('<i r="1"><x v="1"/></i>')
    expect(table).toContain('name="Total &lt; &quot;wave&quot; &amp; length" fld="4" subtotal="sum" numFmtId="164"')
  })

  it('retains computed output, including zeros and blanks, in readers without pivot calculation', () => {
    const parsed = readXlsx(writeWorkbook(book).bytes)
    const grid = parsed.sheets[0]!.grid
    expect(grid.pivotTables?.[0]?.name).toEqual('PivotTable1')
    const value = (r: number, c: number) => grid.cells.find((cell) => cell.row === r && cell.column === c)?.rawValue
    expect(value(3, 2)).toBe('6')
    expect(value(3, 4)).toBe('0')
    expect(value(4, 3)).toBe('7')
    expect(value(5, 2) || null).toBeNull()
    expect(value(5, 5)).toBe('1')
    // A read workbook has just the display grid, so rewriting still reports that the live pivot was lost.
    expect(writeXlsx(parsed).losses.some((loss) => loss.feature === 'pivotTables')).toBe(true)
  })

  it('provides independent caches and computes all summaries with empty columns', () => {
    const cases = [
      ['sum', 6], ['average', 3], ['min', 2], ['max', 4], ['count', 2], ['var', 2], ['stdDev', Math.sqrt(2)],
    ] as const
    const sheets = cases.map(([aggregate]) => ({ name: aggregate, pivot: { ...pivot, aggregate, columns: [], rows: ['Site', 'Date code'] } }))
    const { bytes } = writeWorkbook({ sheets: [records, ...sheets] })
    const parsed = readXlsx(bytes)
    cases.forEach(([, value], i) => {
      const grid = parsed.sheets[i + 1]!.grid
      expect(grid.pivotTables?.[0]?.name).toBe('PivotTable' + (i + 1))
      expect(Number(grid.cells.find((c) => c.row === 1 && c.column === 2)?.rawValue)).toBeCloseTo(value)
    })
    expect(partText(bytes, 'xl/pivotTables/pivotTable7.xml')).toContain('<colItems count="1"><i/></colItems>')
  })

  it('rejects ambiguous fields, invalid aggregate inputs and unintended overwrites', () => {
    const compile = (overrides: Partial<PivotSpec>, data: SheetSpec = records) =>
      toSheetDoc({ sheets: [data, { name: 'Test', pivot: { ...pivot, ...overrides } }] })
    expect(() => compile({ rows: [] })).toThrow(/requires a row/)
    expect(() => compile({ value: 'Missing' })).toThrow(/no field/)
    expect(() => compile({ columns: ['Run'] })).toThrow(/distinct/)
    expect(() => compile({ columns: [], value: 'Site' })).toThrow(/numeric/)
    expect(() => compile({}, { ...records, rows: [['A', 'a'], [1, 2]] })).toThrow(/unique/)
    expect(() => compile({}, { ...records, rows: [['A'], [{ formula: '1' }]] })).toThrow(/cached/)
    expect(() => toSheetDoc({ sheets: [records, { ...result, rows: [['Keepsake']] }] })).toThrow(/dedicated/)
    expect(() => compile({}, { ...records, rows: [records.rows![0], ...Array.from({ length: 501 }, (_, i) => [i, i, i, false, i])] })).toThrow(/250,000/)
  })
})
