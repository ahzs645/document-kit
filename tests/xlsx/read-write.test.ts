// Reading a workbook and writing it again: what the reader now keeps (formulas, protection, the window, x14
// validations, named styles, the theme), that the writer writes it back, and that what it cannot write is reported.
import { readFileSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

import { readXlsx, writeXlsx } from '../../src/xlsx/index'
import { Ream } from '../../src/ream/core/converter/ream'
import { MAIN, PLAIN_STYLES, handMade, partPaths, partText } from './helpers'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'

const NAMED_STYLES =
  `<styleSheet xmlns="${MAIN}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><u val="double"/><vertAlign val="superscript"/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>` +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders>' +
  '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellStyleXfs>' +
  '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="1" applyFont="1"/>' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0" hidden="1"/></xf></cellXfs>' +
  '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Result" xfId="1"/></cellStyles></styleSheet>'

const SHEET = [
  '<sheetPr><tabColor rgb="FF1F4E79"/></sheetPr>',
  '<dimension ref="A1:D6"/>',
  '<sheetViews><sheetView showZeros="0" view="pageBreakPreview" zoomScale="80" zoomScaleNormal="100" workbookViewId="0"><selection activeCell="C3" sqref="C3"/></sheetView></sheetViews>',
  '<sheetFormatPr defaultRowHeight="35.1" customHeight="1"/>',
  '<cols><col min="1" max="1" width="12" customWidth="1" style="1"/><col min="2" max="3" hidden="1"/><col min="5" max="16384" style="2"/></cols>',
  '<sheetData>',
  '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c><c r="C1" s="2"><f t="array" ref="C1:C2">A1:A2*3</f><v>3</v></c><c r="D1" cm="1"><f t="array" ref="D1:D3">SEQUENCE(3)</f><v>1</v></c></row>',
  '<row r="2" s="1" customFormat="1"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><v>6</v></c></row>',
  '<row r="3" hidden="1"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row>',
  '<row r="5"><c r="B5"><f t="dataTable" ref="B5:B6" dt2D="0" dtr="0" r1="A1"/><v>9</v></c></row>',
  '</sheetData>',
  '<sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000" sheet="1" objects="1" scenarios="1" formatColumns="0" selectLockedCells="1"/>',
  '<protectedRanges><protectedRange password="CC1A" sqref="A1:A9 C1" name="Inputs"/></protectedRanges>',
  '<hyperlinks><hyperlink ref="A1" location="Other!A1" display="Go"/></hyperlinks>',
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
  '<headerFooter differentFirst="1" alignWithMargins="0"><oddHeader>&amp;CQC</oddHeader><firstFooter>&amp;LFirst</firstFooter></headerFooter>',
  `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations count="1" xmlns:xm="${XM}">`,
  '<x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>Other!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A1:A6</xm:sqref></x14:dataValidation>',
  '</x14:dataValidations></ext></extLst>',
].join('')

const THEME =
  '<?xml version="1.0" encoding="UTF-8"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements>' +
  '<a:clrScheme name="T"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="111111"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="123456"/></a:accent1><a:accent2><a:srgbClr val="223456"/></a:accent2><a:accent3><a:srgbClr val="323456"/></a:accent3><a:accent4><a:srgbClr val="423456"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="523456"/></a:accent5><a:accent6><a:srgbClr val="623456"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme>' +
  '<a:fontScheme name="T"><a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="T"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>'

function source(): Uint8Array {
  return handMade({
    sheets: [
      { name: 'Data', xml: SHEET },
      { name: 'Other', xml: '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row></sheetData>', state: 'veryHidden' },
    ],
    styles: NAMED_STYLES,
    workbookHead:
      '<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aA==" workbookSaltValue="cw==" workbookSpinCount="100000" lockStructure="1"/>' +
      '<bookViews><workbookView activeTab="1"/></bookViews>',
    workbookTail: '<calcPr calcId="191029" fullCalcOnLoad="1"/>',
    workbookRels: [['theme', 'theme/theme1.xml']],
    extraParts: [
      { path: 'xl/theme/theme1.xml', xml: THEME, contentType: 'application/vnd.openxmlformats-officedocument.theme+xml' },
      {
        path: 'docProps/app.xml',
        xml: '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><Company>Example &amp; Co</Company></Properties>',
        contentType: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
      },
      { path: 'xl/vbaProject.bin', xml: new Uint8Array([1, 2, 3]), contentType: 'application/vnd.ms-office.vbaProject' },
    ],
  })
}

describe('reading what the writer needs', () => {
  const doc = readXlsx(source())
  const grid = doc.sheets[0]!.grid
  const cell = (ref: string) => grid.cells.find((c) => `${String.fromCharCode(65 + c.column)}${c.row + 1}` === ref)

  it('keeps every kind of formula', () => {
    expect(cell('B1')).toMatchObject({ formula: 'A1*2', sharedFormula: 0, formulaRef: 'B1:B3' })
    expect(cell('B2')).toMatchObject({ sharedFormula: 0 })
    expect(cell('B2')!.formula).toBeUndefined()
    expect(cell('C1')).toMatchObject({ formula: 'A1:A2*3', formulaType: 'array', formulaRef: 'C1:C2' })
    expect(cell('D1')).toMatchObject({ formula: 'SEQUENCE(3)', formulaType: 'array', formulaRef: 'D1:D3', dynamicArray: true })
    expect(cell('B5')).toMatchObject({ formulaType: 'dataTable', formulaRef: 'B5:B6', dataTable: { r1: 'A1' } })
  })

  it('keeps protection, the window and the sheet defaults', () => {
    expect(grid.protection).toEqual({
      sheet: true,
      objects: true,
      scenarios: true,
      formatColumns: false,
      selectLockedCells: true,
      password: { algorithmName: 'SHA-512', hashValue: 'aGFzaA==', saltValue: 'c2FsdA==', spinCount: 100000 },
    })
    expect(grid.protectedRanges).toEqual([
      {
        name: 'Inputs',
        ranges: [
          { startRow: 0, startColumn: 0, endRow: 8, endColumn: 0 },
          { startRow: 0, startColumn: 2, endRow: 0, endColumn: 2 },
        ],
        password: { legacy: 'CC1A' },
      },
    ])
    expect(grid.sheetView).toEqual({ zoomScale: 80, view: 'pageBreakPreview', showZeros: false, activeCell: 'C3', selection: 'C3' })
    expect(grid.tabColorHex).toBe('1F4E79')
    expect(grid.defaultRowHeightPt).toBe(35.1)
    expect(grid.customDefaultRowHeight).toBe(true)
    expect(grid.columns).toContainEqual({ min: 2, max: 3, widthChars: 0, hidden: true })
    expect(grid.rowStyles).toEqual([{ row: 1, styleIndex: 1 }])
    expect(grid.headerFooter).toEqual({ oddHeader: '&CQC', firstFooter: '&LFirst', differentFirst: true, alignWithMargins: false })
  })

  it('reads a 2010-extension list validation', () => {
    expect(grid.dataValidations).toEqual([
      {
        type: 'list',
        ranges: [{ startRow: 0, startColumn: 0, endRow: 5, endColumn: 0 }],
        allowBlank: true,
        showErrorMessage: true,
        formula1: 'Other!$A$1:$A$3',
        extended: true,
      },
    ])
  })

  it('keeps the workbook settings, named styles and parts', () => {
    expect(doc.calcProperties).toEqual({ fullCalcOnLoad: true, calcId: 191029 })
    expect(doc.workbookProtection).toEqual({ lockStructure: true, password: { algorithmName: 'SHA-512', hashValue: 'aA==', saltValue: 'cw==', spinCount: 100000 } })
    expect(doc.activeTab).toBe(1)
    expect(doc.sheets[1]).toMatchObject({ hidden: true, veryHidden: true })
    expect(doc.styles.cellStyles).toEqual([
      { name: 'Normal', xfId: 0, builtinId: 0 },
      { name: 'Result', xfId: 1 },
    ])
    expect(doc.styles.cellXfs[1]).toMatchObject({ xfId: 1 })
    expect(doc.styles.cellXfs[2]).toMatchObject({ applyProtection: true, protection: { locked: false, hidden: true } })
    expect(doc.styles.fonts[1]).toMatchObject({ underline: true, underlineStyle: 'double', vertAlign: 'superscript', family: 2 })
    expect(doc.appProperties).toEqual({ application: 'Microsoft Excel', company: 'Example & Co' })
    expect(doc.unmodelledParts).toEqual(['xl/vbaProject.bin'])
  })
})

describe('writing a read workbook back', () => {
  const s1 = readXlsx(source())
  const { bytes: b1, losses } = writeXlsx(s1)
  const s2 = readXlsx(b1)
  const b2 = writeXlsx(s2).bytes

  it('writes back what it read', () => {
    const strip = (d: typeof s1) => ({
      sheets: d.sheets.map((s) => ({ name: s.name, hidden: s.hidden, veryHidden: s.veryHidden, grid: s.grid })),
      styles: d.styles,
      calc: d.calcProperties,
      wp: d.workbookProtection,
      activeTab: d.activeTab,
      app: d.appProperties,
      names: d.definedNames,
    })
    expect(strip(s2)).toEqual(strip(s1))
    expect(b2).toEqual(writeXlsx(readXlsx(b2)).bytes)
  })

  it('writes the formulas as Excel wrote them', () => {
    const xml = partText(b1, 'xl/worksheets/sheet1.xml')
    expect(xml).toContain('<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c>')
    expect(xml).toContain('<c r="B2"><f t="shared" si="0"/><v>4</v></c>')
    expect(xml).toContain('<c r="D1" cm="1"><f t="array" ref="D1:D3">SEQUENCE(3)</f><v>1</v></c>')
    expect(xml).toContain('<f t="dataTable" ref="B5:B6" r1="A1"/>')
    expect(xml).toContain('<cols><col min="1" max="1" width="12" customWidth="1" style="1"/><col min="2" max="3" width="0" hidden="1"/><col min="5" max="16384" style="2"/></cols>')
    expect(xml).toContain('<row r="2" s="1" customFormat="1">')
    expect(xml).toContain('<sheetFormatPr defaultRowHeight="35.1" customHeight="1"/>')
  })

  it('reports what it does not write, and nothing else', () => {
    expect(losses).toEqual([
      { severity: 'dropped', feature: 'package', detail: 'xl/vbaProject.bin: 1 part(s) not modelled, not written' },
    ])
  })

  it('keeps the theme part byte for byte', () => {
    expect(partPaths(b1)).toContain('xl/theme/theme1.xml')
    expect(partText(b1, 'xl/theme/theme1.xml')).toBe(THEME)
    expect(s2.themePalette?.get('accent1')).toBe('123456')
  })
})

describe('a chart part keeps its own XML', () => {
  const CHART =
    '<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
    '<c:spPr><a:ln><a:prstDash val="sysDot"/></a:ln></c:spPr><c:marker><c:symbol val="triangle"/></c:marker>' +
    '<c:cat><c:numRef><c:f>Data!$A$1:$A$2</c:f><c:numCache><c:formatCode>yyyy-mm-dd</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>46000</c:v></c:pt><c:pt idx="1"><c:v>46001</c:v></c:pt></c:numCache></c:numRef></c:cat>' +
    '<c:val><c:numRef><c:f>Data!$B$1:$B$2</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>' +
    '</c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart><c:dateAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:dateAx>' +
    '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:min val="0.5"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'
  const DRAWING =
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'
  const bytes = handMade({
    sheets: [{ name: 'Data', xml: '<sheetData><row r="1"><c r="A1"><v>46000</v></c><c r="B1"><v>1</v></c></row><row r="2"><c r="A2"><v>46001</v></c><c r="B2"><v>2</v></c></row></sheetData><drawing r:id="rIdD"/>' }],
    extraParts: [
      { path: 'xl/drawings/drawing1.xml', xml: DRAWING, contentType: 'application/vnd.openxmlformats-officedocument.drawing+xml' },
      { path: 'xl/charts/chart1.xml', xml: CHART, contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml' },
      {
        path: 'xl/worksheets/_rels/sheet1.xml.rels',
        xml: '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>',
        contentType: 'application/vnd.openxmlformats-package.relationships+xml',
      },
      {
        path: 'xl/drawings/_rels/drawing1.xml.rels',
        xml: '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>',
        contentType: 'application/vnd.openxmlformats-package.relationships+xml',
      },
    ],
  })

  it('writes the chart as it was, pinned to the same cells', () => {
    const doc = readXlsx(bytes)
    expect(doc.sheets[0]!.charts?.[0]?.anchor).toEqual({ from: { row: 1, column: 3, columnOffsetPt: 1 }, to: { row: 15, column: 9 }, editAs: 'oneCell' })
    const { bytes: out, losses } = writeXlsx(doc)
    expect(losses).toEqual([])
    expect(partText(out, 'xl/charts/chart1.xml')).toBe(CHART)
    expect(partText(out, 'xl/drawings/drawing1.xml')).toContain(
      '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>1</xdr:row>',
    )
  })
})

describe('a chart redrawn from the model', () => {
  it('keeps the references the model has', () => {
    const bytes = handMade({
      sheets: [{ name: 'Data', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }],
    })
    const doc = readXlsx(bytes)
    const chart = {
      type: 'line' as const,
      categories: ['a', 'b'],
      categoriesRef: 'Data!$A$1:$A$2',
      series: [{ name: 'S', nameRef: 'Data!$B$1', values: [1, 2], valuesRef: 'Data!$B$2:$B$3' }],
      hasLegend: false,
    }
    const { bytes: out } = writeXlsx({
      ...doc,
      chartData: new Map([['c', chart]]),
      sheets: [{ ...doc.sheets[0]!, charts: [{ chartPartPath: 'c', widthPt: 100, heightPt: 50, xPt: 0, yPt: 0 }] }],
    })
    const xml = partText(out, 'xl/charts/chart1.xml')
    expect(xml).toContain('<c:f>Data!$B$2:$B$3</c:f>')
    expect(xml).toContain('<c:f>Data!$A$1:$A$2</c:f>')
    expect(xml).toContain('<c:f>Data!$B$1</c:f>')
    expect(xml).not.toContain('Sheet1!')
  })
})

describe('the engine test workbooks, read and written twice', () => {
  const dir = join(__dirname, '../ream/fixtures/real')
  const files = readdirSync(dir).filter((f) => f.endsWith('.xlsx'))
  for (const file of files) {
    it(`${file}: a fixpoint, with formulas kept`, async () => {
      const original = new Uint8Array(readFileSync(join(dir, file)))
      let s1
      try {
        s1 = readXlsx(original)
      } catch {
        return // the engine cannot read it either (an encrypted fixture)
      }
      const b1 = writeXlsx(s1).bytes
      const s2 = readXlsx(b1)
      const b2 = writeXlsx(s2).bytes
      expect(writeXlsx(readXlsx(b2)).bytes).toEqual(b2)
      const formulas = (d: typeof s1) => d.sheets.flatMap((s) => s.grid.cells.filter((c) => c.formula !== undefined || c.sharedFormula !== undefined).map((c) => [s.name, c.row, c.column, c.formula ?? '', c.sharedFormula ?? -1]))
      expect(formulas(s2)).toEqual(formulas(s1))
      // Still reads as a document.
      await Ream.parse(b1).convert('html')
    })
  }
})

describe('the loss report', () => {
  it('names each thing the tree carries that the file will not', () => {
    const doc = readXlsx(handMade({ sheets: [{ name: 'S', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }] }))
    const sheet = doc.sheets[0]!
    const id = doc.resources.put(new Uint8Array([0, 1, 2, 3]))
    const withExtras = {
      ...doc,
      embeddedObjects: 2,
      sheets: [
        {
          ...sheet,
          comments: [{ ref: 'A1', text: 'note', threaded: false }],
          formControls: [{ name: 'Check' }],
          images: [{ resourceId: id, widthPt: 10, heightPt: 10, xPt: 0, yPt: 0 }],
          charts: [{ chartPartPath: 'xl/charts/missing.xml', widthPt: 10, heightPt: 10 }],
        },
      ],
    }
    const { losses } = writeXlsx(withExtras)
    expect(losses.map((l) => `${l.severity} ${l.feature}`).sort()).toEqual([
      'dropped charts',
      'dropped comments',
      'dropped embeddedObjects',
      'dropped formControls',
      'dropped images',
    ])
  })
})
