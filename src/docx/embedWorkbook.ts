/** A workbook object in a Word file, independent of the editable tables made from spreadsheet blocks. */
import { strFromU8, unzipSync } from 'fflate'
import { XMLParser } from 'fast-xml-parser'
import { encodePng } from '../ream/core/png-encode'

export interface EmbeddedWorkbook {
  /** A trusted, macro-free .xlsx, e.g. the bytes returned by writeWorkbook. */
  readonly bytes: Uint8Array
  /** A file name for the visible label. The internal part has a fixed name. */
  readonly name?: string
}

const SHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const BOOK = 'word/embeddings/Workbook.xlsx'
const ICON = 'word/media/workbook-icon.png'

// Inspect the package directory and the content types only. A workbook can have millions of cells.
// This is a format guard for the app's own bytes, not a sanitizer for third-party documents.
function checkWorkbook(bytes: Uint8Array): void {
  let hasBook = false
  const types = '[Content_Types].xml'
  const names = new Set<string>()
  const parts = unzipSync(bytes, {
    filter({ name, originalSize }) {
      const key = name.toLowerCase()
      if (names.has(key) || /(^|\/)\.\.?\/|\\|^\/|%/.test(name) ||
          /(?:^|\/)(?:vba|activex|macrosheets|embeddings|customui)|\.bin$/i.test(name)) {
        throw new Error('document-kit: embedded workbook must be a macro-free .xlsx')
      }
      names.add(key)
      if (name === 'xl/workbook.xml') hasBook = true
      return name === types && originalSize <= 2_000_000
    },
  })
  const manifest = parts[types] && strFromU8(parts[types])
  if (!hasBook || !manifest || /<!DOCTYPE|macroEnabled|macroSheet|vbaProject|activeX|oleObject/i.test(manifest)) {
    throw new Error('document-kit: embedded workbook must be a macro-free .xlsx')
  }
  const reader = new XMLParser({ ignoreAttributes: false, removeNSPrefix: true, isArray: (name) => name === 'Override' })
  const overrides: Record<string, string>[] = reader.parse(manifest).Types?.Override ?? []
  if (!overrides.some((item) => item['@_PartName'] === '/xl/workbook.xml' && item['@_ContentType'] === SHEET + '.main+xml')) {
    throw new Error('document-kit: missing .xlsx workbook content type')
  }
}

// The icon is a small table. The attachment's name is ordinary text next to it, visible even if the reader
// doesn't display embedded objects. No font files, canvas or remote image to load.
function workbookIcon(): Uint8Array {
  const size = 72
  const pixels = new Uint8Array(size * size * 4)
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const corner = Math.max(0, 8 - x, x - 63) ** 2 + Math.max(0, 8 - y, y - 63) ** 2
      if (corner > 64) continue
      const inTable = x >= 12 && x < 60 && y >= 14 && y < 58
      const rule = y < 26 || (y - 22) % 11 < 3 || (x - 12) % 15 < 3
      pixels.set(inTable && rule ? [255, 255, 255, 255] : [7, 104, 81, 255], 4 * (y * size + x))
    }
  }
  return encodePng(size, size, 'rgba', pixels)
}

function objectParagraph(name: string): string {
  const label = name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  return (
    '<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr><w:r>' +
    '<w:object w:dxaOrig="440" w:dyaOrig="440">' +
    '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" ' +
    'path="m0,0l21600,0,21600,21600,0,21600xe" filled="f" stroked="f">' +
    '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>' +
    '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>' +
    `<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:22pt;height:22pt" o:ole="" alt="${label}">` +
    '<v:imagedata r:id="rIdBookIcon" o:title="Workbook"/></v:shape>' +
    '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Icon" ' +
    'ObjectID="_1482910111" r:id="rIdSheet"/></w:object></w:r>' +
    `<w:r><w:rPr><w:position w:val="12"/></w:rPr><w:t xml:space="preserve">  ${label}</w:t></w:r></w:p>`
  )
}

/** Called after the generated package's relationship IDs have been normalized. */
export function embedWorkbook(
  workbook: EmbeddedWorkbook,
  text: Map<string, string>,
  files: Record<string, Uint8Array>,
  names: string[],
): void {
  const name = workbook.name ?? 'Workbook.xlsx'
  if (!/^[^\\/\u0000-\u001f]{1,250}\.xlsx$/i.test(name)) throw new Error('document-kit: expected an .xlsx file name')
  checkWorkbook(workbook.bytes)
  const document = text.get('word/document.xml')!
  const rels = text.get('word/_rels/document.xml.rels')!
  const types = text.get('[Content_Types].xml')!
  const finalSection = document.lastIndexOf('<w:sectPr>')
  if (finalSection < 0 || files[BOOK] || files[ICON]) throw new Error('document-kit: cannot insert workbook in this document')
  text.set('word/document.xml', document.slice(0, finalSection) + objectParagraph(name) + document.slice(finalSection))
  text.set(
    'word/_rels/document.xml.rels',
    rels.replace('</Relationships>',
      `<Relationship Id="rIdSheet" Type="${REL}/package" Target="embeddings/Workbook.xlsx"/>` +
      `<Relationship Id="rIdBookIcon" Type="${REL}/image" Target="media/workbook-icon.png"/></Relationships>`),
  )
  text.set(
    '[Content_Types].xml',
    types.replace('</Types>', `<Override PartName="/${BOOK}" ContentType="${SHEET}"/>` +
      `<Override PartName="/${ICON}" ContentType="image/png"/></Types>`),
  )
  files[BOOK] = workbook.bytes
  files[ICON] = workbookIcon()
  names.push(BOOK, ICON)
}
