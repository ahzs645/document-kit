import { strFromU8, unzipSync, zipSync } from 'fflate'
import { describe, expect, it } from 'vitest'
import { writeDocx } from '../../src/docx'
import { document, paragraph, section, spreadsheet } from '../../src/model'
import { writeWorkbook } from '../../src/xlsx'

const { bytes } = writeWorkbook({
  sheets: [
    { name: 'Source', rows: [['Series', 'Amount'], ['a', 3], ['a', 7]] },
    { name: 'Summary', pivot: { source: 'Source', rows: ['Series'], value: 'Amount', aggregate: 'sum' } },
  ],
})
const report = document([
  section([paragraph('Report'), spreadsheet(bytes, { sheet: 'Summary' })]),
  section([paragraph('Details')]),
], { metadata: { created: '2025-01-01T00:00:00Z' } })

describe('embedded Excel workbook', () => {
  it('writes a stable package with an independent attachment and an editable table', async () => {
    const options = { embeddedWorkbook: { bytes, name: 'Series & "Values".xlsx' } }
    const output = await writeDocx(report, options)
    expect(await writeDocx(report, options)).toEqual(output)
    const files = unzipSync(output)
    const xml = (path: string) => strFromU8(files[path]!)
    const body = xml('word/document.xml')
    expect(body).toContain('<w:tbl>')
    expect(body).toContain('>10</w:t>')
    expect(body).toContain('Series &amp; &quot;Values&quot;.xlsx')
    expect(body.indexOf('<w:object ')).toBeGreaterThan(body.indexOf('Details'))
    expect(body.indexOf('<w:object ')).toBeLessThan(body.lastIndexOf('<w:sectPr>'))
    expect(body).toContain('<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12"')
    expect(body).toContain('r:id="rIdSheet"')
    const rels = xml('word/_rels/document.xml.rels')
    expect(rels).toContain('Id="rIdSheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/Workbook.xlsx"')
    expect(rels).toContain('Target="media/workbook-icon.png"')
    expect(rels).not.toContain('TargetMode="External"')
    expect(xml('[Content_Types].xml')).toContain('PartName="/word/embeddings/Workbook.xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"')
    expect(files['word/embeddings/Workbook.xlsx']).toEqual(bytes)
    expect(files['word/media/workbook-icon.png']?.slice(0, 4)).toEqual(new Uint8Array([137, 80, 78, 71]))
  })

  it('keeps an ordinary spreadsheet block free of embedded workbooks', async () => {
    const files = unzipSync(await writeDocx(report))
    expect(Object.keys(files).some((path) => path.includes('/embeddings/'))).toBe(false)
    expect(strFromU8(files['word/document.xml']!)).not.toContain('<w:object')
  })

  it('refuses package paths, mislabeled content, macro projects and nested objects', async () => {
    const files = unzipSync(bytes)
    const embed = (input: Uint8Array, name = 'Book.xlsx') => writeDocx(report, { embeddedWorkbook: { bytes: input, name } })
    await expect(embed(bytes, '../Book.xlsx')).rejects.toThrow(/file name/)
    await expect(embed(bytes, 'Book.xlsm')).rejects.toThrow(/file name/)
    await expect(embed(zipSync({}))).rejects.toThrow(/macro-free/)
    await expect(embed(zipSync({ ...files, 'xl/vbaProject.bin': new Uint8Array() }))).rejects.toThrow(/macro-free/)
    await expect(embed(zipSync({ ...files, 'xl/embeddings/child.xlsx': bytes }))).rejects.toThrow(/macro-free/)
    const manifest = strFromU8(files['[Content_Types].xml']!).replace('spreadsheetml.sheet.main+xml', 'ms-excel.sheet.macroEnabled.main+xml')
    await expect(embed(zipSync({ ...files, '[Content_Types].xml': new TextEncoder().encode(manifest) }))).rejects.toThrow(/macro-free/)
  })
})
