import { describe, expect, it } from 'vitest'

import type { SheetDoc } from '../../src/xlsx/index'
import {
  excelDate,
  excelSerial,
  legacyPasswordHash,
  readXlsx,
  sha512Password,
  toSheetDoc,
  workbook,
  writeWorkbook,
  writeXlsx,
} from '../../src/xlsx/index'
import { parseChart } from '../../src/ream/core/drawingml/chart-parser'
import { parseTheme } from '../../src/ream/core/drawingml/theme-parser'
import { OFFICE_2023_THEME_PALETTE, makeColorResolver } from '../../src/ream/core/drawingml/colors'
import { TINY_PNG, partPaths, partText } from './helpers'

import { fullWorkbook } from './fixture'

describe('document-kit/xlsx: building', () => {
  it('freezes the description it is given', () => {
    const book = workbook(fullWorkbook())
    expect(Object.isFrozen(book)).toBe(true)
    expect(Object.isFrozen(book.sheets[0]!.rows)).toBe(true)
    expect(() => workbook({ sheets: [{ name: 'A' }, { name: 'a' }] })).toThrow(/two sheets/)
    expect(() => workbook({ sheets: [{ name: 'bad/name' }] })).toThrow(/sheet name/)
  })

  it('leaves out a one-cell merge and refuses overlapping ones', () => {
    const doc = toSheetDoc({ sheets: [{ name: 'S', merges: ['A1:A1', 'B1:C2'] }] })
    expect(doc.sheets[0]!.grid.merges).toEqual([{ startRow: 0, startColumn: 1, endRow: 1, endColumn: 2 }])
    expect(() => toSheetDoc({ sheets: [{ name: 'S', merges: ['A1:B2', 'B2:C3'] }] })).toThrow(/overlap/)
  })

  it('writes dates as serial numbers by their UTC date, with a date format', () => {
    expect(excelDate(new Date(Date.UTC(2026, 10, 29)))).toBe(46355)
    expect(excelSerial(1900, 3, 1)).toBe(61)
    const doc = toSheetDoc({ sheets: [{ name: 'S', rows: [[new Date(Date.UTC(2026, 10, 29, 12))]] }] })
    const cell = doc.sheets[0]!.grid.cells[0]!
    expect(cell.rawValue).toBe('46355.5')
    expect(doc.styles.numFmts.get(doc.styles.cellXfs[cell.styleIndex!]!.numFmtId)).toBe('yyyy-mm-dd')
  })
})

describe('document-kit/xlsx: formulas', () => {
  const { bytes } = writeWorkbook(fullWorkbook())
  const sheetXml = partText(bytes, 'xl/worksheets/sheet1.xml')
  const doc = readXlsx(bytes)
  const cells = new Map(doc.sheets[0]!.grid.cells.map((c) => [`${c.row}:${c.column}`, c]))

  it('writes a formula with the value it comes to', () => {
    expect(sheetXml).toContain('<c r="C2"><f>AVERAGE($B$2:B2)</f><v>10</v></c>')
    expect(cells.get('6:1')).toMatchObject({ formula: 'SUM(B2:B6)', rawValue: '60', type: 'n' })
  })

  it('writes a text result as str, an error as e', () => {
    expect(cells.get('9:2')).toMatchObject({ formula: '"ok"', type: 'str', rawValue: 'ok' })
    expect(cells.get('9:1')).toMatchObject({ formula: 'NA()', type: 'e', rawValue: '#N/A' })
    expect(cells.get('9:0')).toMatchObject({ type: 'e', rawValue: '#N/A' })
  })

  it('writes an array formula over its range and a dynamic one with its metadata', () => {
    expect(cells.get('2:5')).toMatchObject({ formula: 'B2:B6*2', formulaType: 'array', formulaRef: 'F3:F7' })
    expect(cells.get('0:6')).toMatchObject({ formula: 'SEQUENCE(3)', formulaType: 'array', formulaRef: 'G1', dynamicArray: true })
    expect(sheetXml).toContain('<c r="G1" cm="1"><f t="array" ref="G1">SEQUENCE(3)</f><v>1</v></c>')
    expect(partPaths(bytes)).toContain('xl/metadata.xml')
    expect(partText(bytes, 'xl/metadata.xml')).toContain('XLDAPR')
  })

  it('asks Excel to recalculate on open', () => {
    expect(partText(bytes, 'xl/workbook.xml')).toContain('<calcPr fullCalcOnLoad="1"/>')
    expect(doc.calcProperties).toEqual({ fullCalcOnLoad: true })
    const plain = writeWorkbook({ sheets: [{ name: 'S', rows: [[1]] }] })
    expect(partText(plain.bytes, 'xl/workbook.xml')).not.toContain('calcPr')
  })

  it('keeps rich text runs in the shared strings', () => {
    expect(doc.sharedStringRuns?.find((r) => r)?.map((r) => r.text)).toEqual(['Rich ', 'text'])
    expect(partText(bytes, 'xl/sharedStrings.xml')).toContain('<r><rPr><b/></rPr><t xml:space="preserve">Rich </t></r>')
  })
})

describe('document-kit/xlsx: protection, visibility and the window', () => {
  const { bytes } = writeWorkbook(fullWorkbook())
  const doc = readXlsx(bytes)
  const grid = doc.sheets[0]!.grid

  it('protects the sheet, with the legacy hash and an editable range', () => {
    expect(legacyPasswordHash('password')).toBe('83AF')
    expect(grid.protection).toMatchObject({ sheet: true, objects: true, scenarios: true, formatColumns: false, password: { legacy: legacyPasswordHash('secret') } })
    expect(grid.protectedRanges).toEqual([{ name: 'Inputs', ranges: [{ startRow: 1, startColumn: 1, endRow: 5, endColumn: 1 }] }])
  })

  it('makes the same SHA-512 hash for the same salt', () => {
    const salt = new Uint8Array(16).fill(7)
    const a = sha512Password('pw', { salt, spinCount: 10 })
    expect(a).toEqual(sha512Password('pw', { salt, spinCount: 10 }))
    expect(a.algorithmName).toBe('SHA-512')
    expect(atob(a.hashValue!)).toHaveLength(64)
  })

  it('hides rows, columns and a sheet; keeps column and row defaults', () => {
    expect(grid.rowHeights.find((r) => r.row === 4)).toMatchObject({ hidden: true })
    expect(grid.rowHeights.find((r) => r.row === 6)).toMatchObject({ heightPt: 24, customHeight: true })
    expect(grid.columns.find((c) => c.min === 4)).toMatchObject({ hidden: true })
    expect(grid.columnStyles?.[0]).toMatchObject({ min: 2, max: 2 })
    expect(grid.defaultRowHeightPt).toBe(16.5)
    expect(grid.customDefaultRowHeight).toBe(true)
    expect(doc.sheets[1]!.hidden).toBe(true)
  })

  it('keeps the tab colour, zoom, gridlines, freeze and selection', () => {
    expect(grid.tabColorHex).toBe('70AD47')
    expect(grid.showGridLines).toBe(false)
    expect(grid.pane).toEqual({ frozenRows: 1, frozenCols: 1 })
    expect(grid.sheetView).toMatchObject({ zoomScale: 85, tabSelected: true, activeCell: 'B2' })
  })
})

describe('document-kit/xlsx: validations', () => {
  const { bytes } = writeWorkbook(fullWorkbook())
  const xml = partText(bytes, 'xl/worksheets/sheet1.xml')
  const dvs = readXlsx(bytes).sheets[0]!.grid.dataValidations ?? []

  it('writes a list from another sheet in the 2010 extension', () => {
    expect(xml).toContain('<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" prompt="Pick a code">')
    expect(xml).toContain('<x14:formula1><xm:f>Codes!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>E2:E6</xm:sqref>')
    expect(dvs.find((d) => d.extended)).toMatchObject({ type: 'list', formula1: 'Codes!$A$1:$A$3' })
  })

  it('writes a literal list and a number range in the main section', () => {
    expect(dvs.find((d) => d.formula1 === '"Pass,Fail"')).toMatchObject({ type: 'list' })
    expect(dvs.find((d) => d.type === 'decimal')).toMatchObject({ formula1: '0', formula2: '100', error: 'Out of range' })
  })
})

describe('document-kit/xlsx: workbook parts', () => {
  const { bytes } = writeWorkbook(fullWorkbook())
  const doc = readXlsx(bytes)

  it('writes a theme the reader can use', () => {
    const palette = parseTheme(new TextEncoder().encode(partText(bytes, 'xl/theme/theme1.xml')))
    expect(palette.get('accent1')).toBe('4472C4')
    expect(doc.themePart).toBeDefined()
  })

  it('writes the document properties', () => {
    expect(doc.info).toMatchObject({ title: 'Control chart', author: 'Test Author' })
    expect(doc.info?.creationDate?.toISOString()).toBe('2026-01-01T00:00:00.000Z')
    expect(doc.appProperties).toEqual({ company: 'Example Co' })
  })

  it('writes headers, footers, hyperlinks, print titles and area', () => {
    const grid = doc.sheets[0]!.grid
    expect(grid.headerFooter).toEqual({ oddHeader: '&C&B QC chart', oddFooter: '&L&D&RPage &P of &N' })
    expect(grid.hyperlinks).toEqual([
      { ref: 'H1', relId: 'rIdLink1', target: 'https://example.com/qc' },
      { ref: 'H2', location: "'Codes'!A1", display: "'Codes'!A1" },
    ])
    expect(doc.definedNames).toEqual([
      { name: '_xlnm.Print_Area', localSheetId: 0, value: 'QC!$A$1:$H$12' },
      { name: '_xlnm.Print_Titles', localSheetId: 0, value: 'QC!$1:$1' },
      { name: 'Limit', value: 'QC!$F$2' },
    ])
    expect(grid.pageSetup).toMatchObject({ orientation: 'landscape', paperSize: 1, fitToWidth: 1, fitToHeight: 0 })
    expect(grid.fitToPage).toBe(true)
  })
})

describe('document-kit/xlsx: pictures, text boxes and charts', () => {
  const { bytes, losses } = writeWorkbook(fullWorkbook())
  const doc = readXlsx(bytes)
  const s = doc.sheets[0]!

  it('reports nothing lost', () => {
    expect(losses).toEqual([])
  })

  it('places a picture by its cell, with its name and alt text', () => {
    expect(partPaths(bytes)).toContain('xl/media/image1.png')
    expect(s.images).toHaveLength(1)
    expect(s.images![0]).toMatchObject({ widthPt: 72, heightPt: 36, name: 'Logo', altText: 'A logo', anchor: { from: { row: 1, column: 9 } } })
    expect(doc.resources.get(s.images![0]!.resourceId)).toEqual(TINY_PNG)
  })

  it('writes a text box with styled paragraphs', () => {
    const drawing = partText(bytes, 'xl/drawings/drawing1.xml')
    expect(drawing).toContain('<xdr:cNvSpPr txBox="1"/>')
    expect(drawing).toContain('<a:r><a:rPr lang="en-US" sz="900" b="1"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:rPr><a:t>Disclaimer</a:t></a:r>')
    expect(drawing).toContain('<xdr:twoCellAnchor><xdr:from><xdr:col>9</xdr:col>')
    const shape = s.shapes?.[0]
    const text = shape?.text?.content.flatMap((e) => (e.kind === 'paragraph' ? [e.paragraph.runs.map((r) => r.text).join('')] : []))
    expect(text).toEqual(['Disclaimer', 'Results relate only to the samples tested.'])
    expect(shape?.fill).toMatchObject({ kind: 'solid', colorHex: 'FFFFE0' })
  })

  it('writes a chart that reads its cells, with its caches, date axis, dashes and markers', () => {
    const xml = partText(bytes, 'xl/charts/chart1.xml')
    expect(xml).toContain('<c:f>QC!$B$2:$B$6</c:f>')
    expect(xml).toContain('<c:f>QC!$A$2:$A$6</c:f><c:numCache><c:formatCode>d-mmm</c:formatCode>')
    expect(xml).toContain('<c:dateAx>')
    expect(xml).toContain('<a:prstDash val="dash"/>')
    expect(xml).toContain('<c:marker><c:symbol val="diamond"/>')
    expect(xml).toContain('<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>')
    expect(xml).toContain('<c:scaling><c:orientation val="minMax"/><c:max val="20"/><c:min val="5"/></c:scaling>')
    const chart = parseChart(new TextEncoder().encode(xml), makeColorResolver(OFFICE_2023_THEME_PALETTE))!
    expect(chart.type).toBe('line')
    expect(chart.series[0]!.values).toEqual([10, 11, 12, 13, 14])
    expect(chart.series[0]!.name).toBe('Result')
    expect(chart.series[1]!.values).toEqual([10, 10.5, 11, 11.5, 12])
    expect(s.charts?.[0]?.anchor?.from).toEqual({ row: 9, column: 9 })
  })
})

describe('document-kit/xlsx: round trip', () => {
  // Everything the writer writes, without what only reading adds (resolved table colours, the theme palette).
  function surface(d: SheetDoc): unknown {
    return {
      sheets: d.sheets.map((s) => ({
        name: s.name,
        hidden: s.hidden,
        grid: { ...s.grid, tables: undefined },
        images: s.images,
        charts: s.charts?.map((c) => ({ ...c, chartPartPath: undefined })),
        shapes: s.shapes?.length,
      })),
      styles: d.styles,
      sharedStrings: d.sharedStrings,
      sharedStringRuns: d.sharedStringRuns,
      definedNames: d.definedNames,
      calcProperties: d.calcProperties,
      info: d.info,
      appProperties: d.appProperties,
      chartParts: [...(d.chartParts?.values() ?? [])],
    }
  }

  it('reads back what it wrote, and writes the same bytes again', () => {
    const b1 = writeWorkbook(fullWorkbook()).bytes
    const s1 = readXlsx(b1)
    const b2 = writeXlsx(s1).bytes
    const s2 = readXlsx(b2)
    const b3 = writeXlsx(s2).bytes
    expect(surface(s2)).toEqual(surface(s1))
    expect(b3).toEqual(b2)
    // The first write and the rewrite differ only where a read workbook names its own parts.
    expect(partText(b2, 'xl/worksheets/sheet1.xml')).toEqual(partText(b1, 'xl/worksheets/sheet1.xml'))
    expect(partText(b2, 'xl/styles.xml')).toEqual(partText(b1, 'xl/styles.xml'))
    expect(partText(b2, 'xl/charts/chart1.xml')).toEqual(partText(b1, 'xl/charts/chart1.xml'))
  })

  it('compiles the same description to the same bytes', () => {
    expect(writeWorkbook(fullWorkbook()).bytes).toEqual(writeWorkbook(fullWorkbook()).bytes)
  })
})
