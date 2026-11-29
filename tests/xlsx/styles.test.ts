import { describe, expect, it } from 'vitest'

import { mergeStyles, readXlsx, style, themeRoles, toSheetDoc, writeWorkbook } from '../../src/xlsx/index'
import { partText } from './helpers'

describe('document-kit/xlsx styles', () => {
  it('keeps one xf per distinct look, however many cells use it', () => {
    const red = { font: { bold: true, color: 'C00000' }, fill: 'FFF2CC', border: { all: 'thin' as const } }
    const rows = Array.from({ length: 500 }, (_, i) => [{ value: i, style: { ...red } }, { value: `n${i}`, style: red }])
    const doc = toSheetDoc({ sheets: [{ name: 'S', rows }] })
    // Normal + the one look.
    expect(doc.styles.cellXfs).toHaveLength(2)
    expect(doc.styles.fonts).toHaveLength(2)
    expect(doc.styles.borders).toHaveLength(2)
  })

  it('starts the fills with the two Excel requires', () => {
    const doc = toSheetDoc({ sheets: [{ name: 'S', rows: [[{ value: 1, style: { fill: '#ffff00' } }]] }] })
    expect(doc.styles.fills[0]).toEqual({ patternType: 'none' })
    expect(doc.styles.fills[1]).toEqual({ patternType: 'gray125' })
    expect(doc.styles.fills[2]).toEqual({ patternType: 'solid', fgColorHex: 'FFFF00' })
  })

  it('writes a built-in number format by its id and a custom one from 164', () => {
    const doc = toSheetDoc({
      sheets: [
        {
          name: 'S',
          rows: [[
            { value: 1, style: { numFmt: '0.00' } },
            { value: 2, style: { numFmt: '0.000' } },
            { value: 3, style: { numFmt: '0.0000' } },
            { value: 4, style: { numFmt: '0.000' } },
          ]],
        },
      ],
    })
    expect(doc.styles.cellXfs.map((x) => x.numFmtId)).toEqual([0, 2, 164, 165])
    expect([...doc.styles.numFmts]).toEqual([
      [164, '0.000'],
      [165, '0.0000'],
    ])
  })

  it('merges styles without changing either', () => {
    const base = style({ font: { name: 'Arial', size: 9 }, fill: 'EEEEEE', numFmt: '0.0' })
    const red = mergeStyles(base, { font: { color: 'FF0000' }, numFmt: '0.00' })
    expect(red).toEqual({ font: { name: 'Arial', size: 9, color: 'FF0000' }, fill: 'EEEEEE', numFmt: '0.00' })
    expect(base).toEqual({ font: { name: 'Arial', size: 9 }, fill: 'EEEEEE', numFmt: '0.0' })
    expect(Object.isFrozen(base)).toBe(true)
  })

  it('writes cell protection and reads it back', () => {
    const { bytes } = writeWorkbook({
      sheets: [{ name: 'S', rows: [[{ value: 'input', style: { protection: { locked: false } } }, { formula: '1+1', value: 2, style: { protection: { hidden: true } } }]] }],
    })
    const doc = readXlsx(bytes)
    const xfs = doc.sheets[0]!.grid.cells.map((c) => doc.styles.cellXfs[c.styleIndex ?? 0]!)
    expect(xfs[0]!.protection).toEqual({ locked: false })
    expect(xfs[1]!.protection).toEqual({ hidden: true })
    expect(partText(bytes, 'xl/styles.xml')).toContain('<protection locked="0"/>')
  })

  it('names the theme roles as cell styles Excel lists', () => {
    const roles = themeRoles({ table: { headerFill: '1F4E79', headerText: { color: 'FFFFFF', bold: true } } })
    const { bytes } = writeWorkbook({
      styles: { ...roles },
      sheets: [{ name: 'S', rows: [[{ value: 'H', style: 'header' }], [{ value: 1, style: 'value' }], [{ value: 'n', style: roles.note }]] }],
    })
    const doc = readXlsx(bytes)
    expect(doc.styles.cellStyles?.map((s) => s.name)).toEqual(['Normal', 'Header', 'Value', 'Note'])
    const header = doc.styles.cellXfs[doc.sheets[0]!.grid.cells[0]!.styleIndex!]!
    expect(doc.styles.fills[header.fillId]).toEqual({ patternType: 'solid', fgColorHex: '1F4E79' })
    expect(doc.styles.fonts[header.fontId]).toMatchObject({ bold: true, colorHex: 'FFFFFF' })
    expect(header.xfId).toBe(1)
  })

  it('refuses a colour that is not six hex digits', () => {
    expect(() => toSheetDoc({ sheets: [{ name: 'S', rows: [[{ value: 1, style: { fill: 'red' } }]] }] })).toThrow(/hex colour/)
  })
})
