/**
 * Browser case: build a workbook with `document-kit/xlsx` from the built package, write it, read it back in the page
 * and check formulas, styles, a validation, protection and a chart survived. Made-up content only. Throws on failure;
 * returns a JSON-serialisable summary.
 */
import { mergeStyles, readXlsx, themeRoles, writeWorkbook, writeXlsx } from 'document-kit/xlsx'

function check(ok, message) {
  if (!ok) throw new Error(message)
}

export default async function run() {
  const roles = themeRoles({ table: { headerFill: '1F4E79', headerText: { color: 'FFFFFF', bold: true } } })
  const warn = mergeStyles(roles.value, { font: { color: 'C00000' } })
  const { bytes, losses } = writeWorkbook({
    properties: { title: 'Browser workbook' },
    styles: { ...roles },
    sheets: [
      {
        name: 'Results',
        columns: [16, 12, 12],
        rows: [
          [{ value: 'Sample', style: 'header' }, { value: 'Value', style: 'header' }, { value: 'Double', style: 'header' }],
          ['S-1', { value: 4.2, style: 'value' }, { formula: 'B2*2', value: 8.4, style: 'value' }],
          ['S-2', { value: 7.5, style: warn }, { formula: 'B3*2', value: 15, style: 'value' }],
          [{ value: 'Total', style: 'label' }, { formula: 'SUM(B2:B3)', value: 11.7 }],
        ],
        validations: [{ range: 'A2:A3', type: 'list', source: 'Codes!$A$1:$A$2' }],
        protection: { password: 'x' },
        charts: [{ type: 'column', at: 'E2', series: [{ values: 'B2:B3', categories: 'A2:A3', name: { ref: 'B1' } }] }],
        freeze: 'A2',
      },
      { name: 'Codes', rows: [['S-1'], ['S-2']], hidden: true },
    ],
  })
  check(losses.length === 0, `losses: ${JSON.stringify(losses)}`)
  check(bytes[0] === 0x50 && bytes[1] === 0x4b, 'not a zip')

  const doc = readXlsx(bytes)
  const cells = doc.sheets[0].grid.cells
  const total = cells.find((c) => c.row === 3 && c.column === 1)
  check(total && total.formula === 'SUM(B2:B3)' && total.rawValue === '11.7', 'formula lost')
  check(doc.sheets[0].grid.protection?.sheet === true, 'protection lost')
  check(doc.sheets[0].grid.dataValidations?.[0]?.extended === true, 'validation lost')
  check(doc.sheets[0].charts?.length === 1, 'chart lost')
  check(doc.sheets[1].hidden === true, 'hidden sheet shown')
  const again = writeXlsx(doc).bytes
  check(writeXlsx(readXlsx(again)).bytes.length === again.length, 'rewrite not stable')
  return { bytes: bytes.length, sheets: doc.sheets.length, cells: cells.length, styles: doc.styles.cellXfs.length }
}
