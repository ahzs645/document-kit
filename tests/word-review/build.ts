import { strToU8, unzipSync, zipSync, strFromU8 } from 'fflate'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const NAMESPACES = `xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:v="urn:schemas-microsoft-com:vml"`

export const documentXml = (body: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}</w:body></w:document>`

export type Parts = Record<string, string>

const PART_TYPES: Record<string, [string, string]> = {
  'word/comments.xml': ['comments', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'],
  'word/commentsExtended.xml': ['commentsExtended', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended'],
  'word/footnotes.xml': ['footnotes', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'],
  'word/styles.xml': ['styles', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'],
  'word/numbering.xml': ['numbering', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'],
}

/** A .docx from the text of its body and the parts the test is about. */
export const buildWordFile = (body: string, parts: Parts = {}, links: Record<string, string> = {}): Uint8Array => {
  const names = Object.keys(parts)
  const relationships = [
    ...names.flatMap((name, index) => {
      const type = PART_TYPES[name]
      return type === undefined ? [] : [`<Relationship Id="rId${index + 1}" Type="${type[1]}" Target="${name.replace('word/', '')}"/>`]
    }),
    ...Object.entries(links).map(
      ([id, target]) =>
        `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/>`,
    ),
  ].join('')
  return zipSync(
    Object.fromEntries(
      Object.entries({
        '[Content_Types].xml': `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
        '_rels/.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
        'word/document.xml': documentXml(body),
        'word/_rels/document.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`,
        ...parts,
      }).map(([name, text]) => [name, strToU8(text)]),
    ),
  )
}

export const partText = (file: Uint8Array, path: string): string => strFromU8(unzipSync(file)[path] ?? new Uint8Array())

export const commentsXml = (comments: string): string => `<?xml version="1.0"?><w:comments ${NAMESPACES}>${comments}</w:comments>`

export const run = (text: string, properties = ''): string =>
  `<w:r>${properties === '' ? '' : `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`

export const deletedRun = (text: string): string => `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`

const stamp = (id: number, author: string) => `w:id="${id}" w:author="${author}" w:date="2026-03-0${(id % 9) + 1}T10:00:00Z"`

export const inserted = (id: number, author: string, content: string): string => `<w:ins ${stamp(id, author)}>${content}</w:ins>`
export const deleted = (id: number, author: string, content: string): string => `<w:del ${stamp(id, author)}>${content}</w:del>`
export const stampOf = stamp
