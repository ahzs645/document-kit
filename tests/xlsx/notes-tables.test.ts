// Cell notes and calculated table columns: what the builder writes, that the reader reads them back, and that a
// workbook read and written again keeps them.
import { describe, expect, it } from 'vitest'

import { readXlsx, writeWorkbook, writeXlsx, type WorkbookSpec } from '../../src/xlsx/index'
import { partPaths, partText } from './helpers'

const BOOK: WorkbookSpec = {
  sheets: [
    {
      name: 'Entries',
      columns: [10, 30, 12],
      rows: [
        ['Code', 'Text', 'Length'],
        [1, 'first line', { formula: 'LEN(Entries[[#This Row],[Text]])', value: 10 }],
        [2, 'second', { formula: 'LEN(Entries[[#This Row],[Text]])', value: 6 }],
      ],
      tables: [{ range: 'A1:C3', name: 'Entries', style: 'TableStyleMedium7', formulas: { Length: 'LEN(Entries[[#This Row],[Text]])' } }],
      notes: [
        { at: 'A1', author: 'Clerk', text: 'Always fill this in', width: 120, height: 40 },
        { at: 'B1', text: [{ text: 'Max ', bold: true }, '35 characters'] },
        { at: 'C2', text: 'shown', shown: true },
      ],
    },
  ],
}

describe('cell notes', () => {
  it('writes a comments part and its VML drawing, with nothing lost', () => {
    const { bytes, losses } = writeWorkbook(BOOK)
    expect(losses).toEqual([])
    expect(partPaths(bytes)).toEqual(expect.arrayContaining(['xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml']))
    expect(partText(bytes, '[Content_Types].xml')).toContain('Extension="vml"')
    expect(partText(bytes, 'xl/worksheets/sheet1.xml')).toMatch(/<legacyDrawing r:id="rIdVml1"\/><tableParts/)
    const vml = partText(bytes, 'xl/drawings/vmlDrawing1.vml')
    expect(vml.match(/ObjectType="Note"/g)).toHaveLength(3)
    expect(vml.match(/<x:Visible\/>/g)).toHaveLength(1)
  })

  it('reads back as written: author, text, runs, box', () => {
    const doc = readXlsx(writeWorkbook(BOOK).bytes)
    const comments = doc.sheets[0]!.comments!
    expect(comments.map((c) => [c.ref, c.author, c.text])).toEqual([
      ['A1', 'Clerk', 'Always fill this in'],
      ['B1', undefined, 'Max 35 characters'],
      ['C2', undefined, 'shown'],
    ])
    expect(comments[0]!.runs?.[0]).toMatchObject({ text: 'Clerk:', bold: true, fontName: 'Tahoma', sizePt: 9 })
    expect(comments[1]!.runs?.[0]).toMatchObject({ text: 'Max ', bold: true })
    // A1's box: one column right of the cell, 15 px in, from the first row (2 px down). 120 pt across ends
    // inside B (161.25 pt wide) at 175 px; 40 pt down rows of 15 pt ends 15 px into the third row.
    expect(comments[0]!.anchor).toEqual([1, 15, 0, 2, 1, 175, 2, 15])
    expect(comments[2]!.shown).toBeDefined()
    expect(comments[0]!.shown).toBeUndefined()
  })

  it('keeps the notes when a workbook is read and written again', () => {
    const first = readXlsx(writeWorkbook(BOOK).bytes)
    const { bytes, losses } = writeXlsx(first)
    expect(losses).toEqual([])
    expect(readXlsx(bytes).sheets[0]!.comments).toEqual(first.sheets[0]!.comments)
  })
})

describe('calculated table columns', () => {
  it('writes the formula into the table part and reads it back', () => {
    const { bytes } = writeWorkbook(BOOK)
    expect(partText(bytes, 'xl/tables/table1.xml')).toContain(
      '<tableColumn id="3" name="Length"><calculatedColumnFormula>LEN(Entries[[#This Row],[Text]])</calculatedColumnFormula></tableColumn>',
    )
    const table = readXlsx(bytes).sheets[0]!.grid.tables![0]!
    expect(table.calculatedColumnFormulas).toEqual([undefined, undefined, 'LEN(Entries[[#This Row],[Text]])'])
    expect(readXlsx(writeXlsx(readXlsx(bytes)).bytes).sheets[0]!.grid.tables![0]!.calculatedColumnFormulas).toEqual(
      table.calculatedColumnFormulas,
    )
  })

  it('refuses a formula for a column the table has not got', () => {
    expect(() =>
      writeWorkbook({ sheets: [{ name: 'S', rows: [['A', 'B']], tables: [{ range: 'A1:B1', formulas: { C: '1' } }] }] }),
    ).toThrow(/has no column "C"/)
  })
})
