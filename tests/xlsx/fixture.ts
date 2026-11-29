// A made-up QC workbook that uses every feature the builder has (no real laboratory, people or results).
import type { WorkbookSpec } from '../../src/xlsx/index'
import { themeRoles } from '../../src/xlsx/index'
import { TINY_PNG } from './helpers'

const roles = themeRoles()

export function fullWorkbook(): WorkbookSpec {
  const days = [1, 2, 3, 4, 5].map((d) => new Date(Date.UTC(2026, 0, d)))
  return {
    properties: { title: 'Control chart', author: 'Test Author', company: 'Example Co', created: new Date(Date.UTC(2026, 0, 1)) },
    styles: { ...roles },
    names: [{ name: 'Limit', value: 'QC!$F$2' }],
    sheets: [
      {
        name: 'QC',
        columns: [{ width: 14 }, { width: 10, style: 'value' }, 10, { hidden: true }, null, { width: 12 }],
        rows: [
          [
            { value: 'Date', style: 'header' },
            { value: 'Result', style: 'header' },
            { value: 'Mean', style: 'header' },
            { value: 'helper', style: 'header' },
          ],
          ...days.map((d, i) => ({
            cells: [
              d,
              { value: 10 + i, style: roles.value },
              { formula: `AVERAGE($B$2:B${i + 2})`, value: 10 + i / 2 },
              { formula: `B${i + 2}*2`, value: (10 + i) * 2 },
            ],
            ...(i === 3 ? { hidden: true } : {}),
          })),
          { cells: [{ value: 'Total', style: 'label' }, { formula: 'SUM(B2:B6)', value: 60 }], height: 24 },
        ],
        cells: {
          F1: { value: 'Limit', style: 'header' },
          F2: { value: 12.5, style: { numFmt: '0.000', protection: { locked: false } } },
          F3: { formula: 'B2:B6*2', array: 'F3:F7', value: 20 },
          G1: { formula: 'SEQUENCE(3)', dynamic: true, value: 1 },
          H1: { value: 'Docs', link: 'https://example.com/qc' },
          H2: { value: 'Codes', link: { location: "'Codes'!A1" } },
          A9: { value: [{ text: 'Rich ', bold: true }, { text: 'text', color: 'C00000' }] },
          A10: { error: '#N/A' },
          B10: { formula: 'NA()', error: '#N/A' },
          C10: { formula: '"ok"', value: 'ok' },
        },
        merges: ['A8:A8', 'A11:C11'],
        freeze: 'B2',
        validations: [
          { range: 'B2:B6', type: 'decimal', formula1: 0, formula2: 100, error: { message: 'Out of range' } },
          { range: 'E2:E6', type: 'list', source: 'Codes!$A$1:$A$3', prompt: { message: 'Pick a code' } },
          { range: 'F2', type: 'list', values: ['Pass', 'Fail'] },
        ],
        conditionalFormats: [
          { range: 'B2:B6', rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['$F$2'], style: { font: { color: 'C00000', bold: true }, fill: 'FFC7CE' } }] },
        ],
        protection: { password: 'secret', allow: { formatColumns: true }, editableRanges: [{ name: 'Inputs', range: 'B2:B6' }] },
        images: [{ data: TINY_PNG, at: 'J2', width: 72, height: 36, name: 'Logo', altText: 'A logo' }],
        textBoxes: [
          {
            at: 'J5',
            to: 'M8',
            text: [{ runs: [{ text: 'Disclaimer', bold: true }] }, 'Results relate only to the samples tested.'],
            font: { size: 9, color: '404040' },
            fill: 'FFFFE0',
            border: { color: '808080', width: 1 },
            verticalAlign: 'middle',
          },
        ],
        charts: [
          {
            type: 'line',
            at: 'J10',
            width: 400,
            height: 240,
            title: 'Results',
            xAxis: { date: true, numFmt: 'd-mmm' },
            yAxis: { min: 5, max: 20, title: 'mg/L' },
            series: [
              { name: { ref: 'B1' }, values: 'B2:B6', categories: 'A2:A6', color: '1F4E79', marker: { symbol: 'circle', size: 6 }, line: { dash: 'dash', width: 1.5 } },
              { name: 'Mean', values: 'C2:C6', categories: 'A2:A6', line: false, marker: { symbol: 'diamond' } },
            ],
          },
        ],
        print: {
          orientation: 'landscape',
          paper: 'letter',
          fitTo: { width: 1, height: 0 },
          margins: { top: 0.5, bottom: 0.5, left: 0.4, right: 0.4 },
          area: 'A1:H12',
          titleRows: '1:1',
          header: { center: '&B QC chart' },
          footer: { left: '&D', right: 'Page &P of &N' },
          gridLines: false,
        },
        view: { zoom: 85, gridLines: false, activeCell: 'B2' },
        tabColor: '70AD47',
        defaultRowHeight: 16.5,
        tables: [],
      },
      { name: 'Codes', rows: [['A1'], ['B2'], ['C3']], hidden: true },
    ],
  }
}

