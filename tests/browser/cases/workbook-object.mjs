/** Export a live PivotTable, an editable range and a complete embedded workbook while offline. */
import { strFromU8, unzipSync } from 'fflate'
import { document, section, spreadsheet } from 'document-kit'
import { writeDocx } from 'document-kit/docx'
import { readXlsx, writeWorkbook } from 'document-kit/xlsx'

export default async function run() {
  const { bytes } = writeWorkbook({
    sheets: [
      { name: 'Readings', rows: [['Series', 'Date code', 'Value'], ['A', 1, 3], ['A', 1, 7], ['B', 2, 0]] },
      { name: 'Summary', pivot: { source: 'Readings', rows: ['Series'], columns: ['Date code'], value: 'Value', aggregate: 'sum' } },
    ],
  })
  const summary = readXlsx(bytes).sheets[1].grid
  if (summary.pivotTables?.length !== 1 || summary.cells.find((c) => c.row === 2 && c.column === 1)?.rawValue !== '10') {
    throw new Error('The authoring pivot or its aggregate is missing')
  }
  const doc = document([section([spreadsheet(bytes, { sheet: 'Summary' })])])
  const result = await writeDocx(doc, { embeddedWorkbook: { bytes } })
  const parts = unzipSync(result)
  const copy = parts['word/embeddings/Workbook.xlsx']
  const xml = strFromU8(parts['word/document.xml'])
  if (!xml.includes('<w:tbl>') || !xml.includes('Excel.Sheet.12')) throw new Error('Missing table or workbook object')
  if (copy?.length !== bytes.length || !copy.every((byte, i) => byte === bytes[i])) throw new Error('Workbook changed')
  return { xlsx: bytes.length, docx: result.length }
}
