import { describe, expect, it } from 'vitest'
import { fitReportTable, fitReportTables, reportSections, type TableBlock } from '../../src/model'

const box = { contentWidth: 500, contentHeight: 680 }
const table: TableBlock = { type: 'table', columnWidths: [1, 9], rows: [
  { role: 'header', cells: ['Description', 'Count'] },
  ...Array.from({ length: 6 }, () => ({ cells: ['Control', '3'] })),
] }
describe('report composition', () => {
  it('borrows only spare column space and keeps short tables intact', () => {
    const result = fitReportTable(table, box)
    expect(result.columnWidths![0]!).toBeGreaterThan(50)
    expect(result.columnWidths!.reduce((a,b)=>a+b,0)).toBeCloseTo(500)
    expect(result.keepTogether).toBe(true)
    expect(result.repeatHeader).toBe(true)
    expect(result.rows.map(r => r.keepWithNext)).toEqual([true,true,true,true,true,true,false])
    expect(table.columnWidths).toEqual([1,9])
    expect(() => fitReportTable(table, box, { edgeRows: -1 })).toThrow()
  })
  it('protects the leading and trailing groups without tying every row together', () => {
    const planned = fitReportTable(table, { ...box, contentHeight: 200 })
    expect(planned.rows.map(r => r.keepWithNext)).toEqual([true,true,false,false,false,true,false])
    expect(planned.rows.every(r => r.cantSplit)).toBe(true)
    const custom = fitReportTable({ ...table, rows: [{ cells: ['A','B'], cantSplit: false }, ...table.rows] }, box)
    expect(custom.rows[0]!.cantSplit).toBe(false)
    const merged: TableBlock = { type:'table', rows:[{ cells:[{content:'A',colSpan:2}] }] }
    expect(fitReportTable(merged,box)).toBe(merged)
  })
  it('uses the section paper and clears running matter between masters', () => {
    const sections = reportSections({
      body: { header: [{type:'paragraph',content:'Head'}], page: { paper:'letter' } },
      plate: { page: { paper:{width:792,height:1224}, orientation:'landscape' } },
    }, [{ master:'body',body:[table] }, {master:'plate',body:[table]}])
    const planned = fitReportTables({sections})
    expect(planned.sections[1]!.header).toEqual([])
    const widths = planned.sections.map(s => (s.body[0] as TableBlock).columnWidths![1]!)
    expect(widths[1]!).toBeGreaterThan(widths[0]!)
    expect(() => reportSections({}, [{master:'constructor',body:[]}])).toThrow('Unknown page master')
  })
})
