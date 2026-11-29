// Test helpers: a minimal .xlsx from hand-written parts, and a look inside a written one.
import { strFromU8, unzipSync, zipSync } from 'fflate'

const CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

const enc = (s: string): Uint8Array => new TextEncoder().encode(s)

export const PLAIN_STYLES =
  `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>'

export interface HandMadeOptions {
  /** Inner XML of each <worksheet> (after the namespaces), one per sheet. */
  readonly sheets: ReadonlyArray<{ readonly name: string; readonly xml: string; readonly state?: string }>
  readonly styles?: string
  /** Extra XML inside <workbook>, after <sheets>. */
  readonly workbookTail?: string
  /** Extra XML inside <workbook>, before <sheets>. */
  readonly workbookHead?: string
  readonly sharedStrings?: ReadonlyArray<string>
  /** More parts, by path, with their content type. */
  readonly extraParts?: ReadonlyArray<{ readonly path: string; readonly xml: string | Uint8Array; readonly contentType: string }>
  /** More workbook relationships, as `[type name, target]` (`['theme', 'theme/theme1.xml']`). */
  readonly workbookRels?: ReadonlyArray<readonly [string, string]>
}

/** A workbook from hand-written worksheet XML. */
export function handMade(opts: HandMadeOptions): Uint8Array {
  const files: Record<string, Uint8Array> = {}
  const overrides: Array<string> = [
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`,
    `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>`,
  ]
  const wbRels: Array<string> = []
  const sheetTags: Array<string> = []
  opts.sheets.forEach((s, i) => {
    const n = i + 1
    files[`xl/worksheets/sheet${n}.xml`] = enc(
      `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${MAIN}" xmlns:r="${R}">${s.xml}</worksheet>`,
    )
    overrides.push(
      `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    )
    wbRels.push(`<Relationship Id="rId${n}" Type="${R}/worksheet" Target="worksheets/sheet${n}.xml"/>`)
    sheetTags.push(`<sheet name="${s.name}" sheetId="${n}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${n}"/>`)
  })
  ;(opts.workbookRels ?? []).forEach(([type, target], i) => {
    wbRels.push(`<Relationship Id="rIdX${i}" Type="${R}/${type}" Target="${target}"/>`)
  })
  wbRels.push(`<Relationship Id="rIdS" Type="${R}/styles" Target="styles.xml"/>`)
  wbRels.push(`<Relationship Id="rIdT" Type="${R}/sharedStrings" Target="sharedStrings.xml"/>`)
  files['xl/workbook.xml'] = enc(
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="${MAIN}" xmlns:r="${R}">${opts.workbookHead ?? ''}<sheets>${sheetTags.join('')}</sheets>${opts.workbookTail ?? ''}</workbook>`,
  )
  files['xl/_rels/workbook.xml.rels'] = enc(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${REL}">${wbRels.join('')}</Relationships>`)
  files['xl/styles.xml'] = enc(opts.styles ?? PLAIN_STYLES)
  const sst = opts.sharedStrings ?? []
  files['xl/sharedStrings.xml'] = enc(
    `<sst xmlns="${MAIN}" count="${sst.length}" uniqueCount="${sst.length}">${sst.map((t) => `<si><t>${t}</t></si>`).join('')}</sst>`,
  )
  for (const p of opts.extraParts ?? []) {
    files[p.path] = typeof p.xml === 'string' ? enc(p.xml) : p.xml
    overrides.push(`<Override PartName="/${p.path}" ContentType="${p.contentType}"/>`)
  }
  files['_rels/.rels'] = enc(
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  files['[Content_Types].xml'] = enc(
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`,
  )
  return zipSync(files)
}

/** The text of one part of a written package (throws if it is missing). */
export function partText(bytes: Uint8Array, path: string): string {
  const files = unzipSync(bytes)
  const data = files[path]
  if (!data) throw new Error(`no part ${path} in ${Object.keys(files).join(', ')}`)
  return strFromU8(data)
}

/** The part paths of a written package. */
export function partPaths(bytes: Uint8Array): Array<string> {
  return Object.keys(unzipSync(bytes)).sort()
}

/** A 2 × 1 PNG (red, blue). */
export const TINY_PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAADUlEQVR4nGP4zwAE/wEHAAH/4iOeWQAAAABJRU5ErkJggg==',
  ),
  (c) => c.charCodeAt(0),
)
