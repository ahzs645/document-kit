/** ECMA-376 §18.10. A pivot's cache, field layout and visible sheet must describe the same snapshot. */
import type { Sheet } from '../ream/core/ir/sheet'
import type { Cell, RowSpec, SheetSpec } from './build'
import type { CellStyle } from './style'
import { cellAddress } from './address'

export interface PivotSpec {
  /** Name of the source sheet. Its first row supplies the field names. */
  readonly source: string
  /** One or more source fields, outermost first. */
  readonly rows: readonly string[]
  readonly columns?: readonly string[]
  /** A single measure. Missing values do not enter the calculation. */
  readonly value: string
  readonly aggregate: 'sum' | 'count' | 'average' | 'min' | 'max' | 'var' | 'stdDev'
  readonly numFmt?: string
  readonly caption?: string
  readonly headerStyle?: CellStyle | string
}

type Scalar = number | string | boolean | null
type Aggregate = PivotSpec['aggregate']
type Tuple = number[]
interface Field {
  readonly name: string
  readonly values: Map<Scalar, number>
  readonly items: Scalar[]
}

const titles: Record<Aggregate, string> = {
  sum: 'Sum', count: 'Count', average: 'Average', min: 'Minimum', max: 'Maximum',
  var: 'Sample variance', stdDev: 'Sample standard deviation',
}
const xmlns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const encoder = new TextEncoder()
const xml = (body: string) => encoder.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body)
const escape = (s: string) => s.replace(/[&<>"\t\n\r]/g, (v) =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\t': '&#9;', '\n': '&#10;', '\r': '&#13;' })[v]!)
const invalid = (why: string): never => { throw new Error(`document-kit/xlsx: pivot ${why}`) }

function scalar(cell: Cell): Scalar {
  if (cell == null || cell === '') return null
  if (typeof cell === 'string') {
    if (cell.length > 32_767 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(cell)) invalid('source contains invalid text')
    return cell
  }
  if (typeof cell === 'boolean') return cell
  if (typeof cell === 'number') return Number.isFinite(cell) ? cell : invalid('source contains a nonfinite number')
  if (cell instanceof Date || Array.isArray(cell.value) || cell.error || (cell.formula && cell.value === undefined)) {
    return invalid('source requires plain or cached text, numbers, booleans or blanks')
  }
  return scalar(cell.value as Cell)
}

function rowValues(row: RowSpec | readonly Cell[] | null | undefined): readonly Cell[] {
  if (!row) return []
  return Array.isArray(row) ? row : (row as RowSpec).cells ?? []
}

// One dictionary per column, in encounter order. The cache records and axis tuples refer to its indices.
// Blanks, false, 0 and the string "0" are distinct.
function cache(source: SheetSpec) {
  const data = source.rows ?? []
  if (source.pivot || source.cells || source.merges?.length || (source.startRow ?? 1) !== 1 || data.length < 2) {
    invalid('source must be a sheet of rows starting at A1 with a header and at least one record')
  }
  const header = rowValues(data[0])
  if (!header.length || header.length > 16_384 || data.length * header.length > 1_000_000) invalid('source must have 1 to 1,000,000 cells within Excel column limits')
  const names = new Set<string>()
  const fields: Field[] = Array.from(header, (cell) => {
    const name = scalar(cell)
    if (typeof name !== 'string' || !name.trim() || name.length > 255 || names.has(name.trim().toLowerCase())) {
      return invalid('field names must be unique non-empty strings up to 255 characters')
    }
    names.add(name.trim().toLowerCase())
    return { name, values: new Map(), items: [] }
  })
  const indexOf = (name: string) => {
    const index = fields.findIndex((field) => field.name === name)
    return index >= 0 ? index : invalid(`source has no field "${name}"`)
  }
  const records = Array.from({ length: data.length - 1 }, (_, i) => {
    const cells = rowValues(data[i + 1])
    if (cells.length > header.length) invalid('record exceeds header width')
    return fields.map(({ values, items }, column) => {
      const value = scalar(cells[column])
      const index = values.get(value)
      if (index !== undefined) return index
      values.set(value, items.length)
      items.push(value)
      return items.length - 1
    })
  })
  return { fields, indexOf, records }
}

function fieldXml({ name, items }: Field): string {
  const kinds = new Set(items.filter((value) => value !== null).map((v) => typeof v))
  const numbers = items.filter((value): value is number => typeof value === 'number')
  const attributes = [
    `count="${items.length}"`,
    `containsString="${+kinds.has('string')}"`,
    `containsBlank="${+items.includes(null)}"`,
    `containsSemiMixedTypes="${+(kinds.has('string') || kinds.has('boolean') || items.includes(null))}"`,
    `containsMixedTypes="${+(kinds.size > 1)}"`,
  ]
  if (numbers.length) {
    attributes.push('containsNumber="1"', `containsInteger="${+numbers.every(Number.isInteger)}"`,
      `minValue="${numbers.reduce((a, b) => Math.min(a, b))}"`, `maxValue="${numbers.reduce((a, b) => Math.max(a, b))}"`)
  }
  if (items.some((v) => typeof v === 'string' && v.length > 255)) attributes.push('longText="1"')
  const entries = items.map((v) => {
    if (v === null) return '<m/>'
    if (typeof v === 'boolean') return `<b v="${+v}"/>`
    if (typeof v === 'number') return `<n v="${v}"/>`
    return `<s v="${escape(v)}"/>`
  })
  return `<cacheField name="${escape(name)}"><sharedItems ${attributes.join(' ')}>${entries.join('')}</sharedItems></cacheField>`
}

function axis(indices: number[], records: Tuple[]) {
  const key = (record: Tuple) => indices.map((i) => record[i]!)
  const unique = new Map<string, Tuple>()
  for (const record of records) {
    const tuple = key(record)
    unique.set(tuple.join(','), tuple)
  }
  const tuples = [...unique.values()].sort((a, b) => {
    for (let j = 0; j < a.length; j++) if (a[j] !== b[j]) return a[j]! - b[j]!
    return 0
  })
  const positions = new Map(tuples.map((tuple, i) => [tuple.join(','), i]))
  const position = (record: Tuple) => positions.get(key(record).join(','))!
  return { indices, tuples, position }
}

type Axis = ReturnType<typeof axis>

function axisXml(kind: 'row' | 'col', { indices, tuples }: Axis): string {
  if (!indices.length) return '<colItems count="1"><i/></colItems>'
  const fields = indices.map((i) => `<field x="${i}"/>`)
  const items = tuples.map((tuple, i) => {
    // r counts the leading items repeated from the previous tuple.
    let repeated = 0
    while (repeated < tuple.length && tuples[i - 1]?.[repeated] === tuple[repeated]) repeated++
    const rest = tuple.slice(repeated).map((v) => `<x v="${v}"/>`)
    return `<i r="${repeated}">${rest.join('')}</i>`
  })
  return `<${kind}Fields count="${fields.length}">${fields.join('')}</${kind}Fields>` +
    `<${kind}Items count="${items.length}">${items.join('')}</${kind}Items>`
}

function pivotFields(fields: Field[], rows: Axis, columns: Axis, measure: number) {
  return fields.map((field, i) => {
    const kind = rows.indices.includes(i) ? 'axisRow' : columns.indices.includes(i) ? 'axisCol' : undefined
    if (!kind) return `<pivotField dataField="${+(i === measure)}" showAll="0"/>`
    const items = field.items.map((_, j) => `<item x="${j}"/>`)
    return `<pivotField axis="${kind}" compact="0" outline="0" showAll="0" defaultSubtotal="0">` +
      `<items count="${items.length}">${items.join('')}</items></pivotField>`
  }).join('')
}

// A single pass per occupied cell, using Welford's update for sample variance.
interface Stats { count: number; sum: number; min: number; max: number; mean: number; m2: number }
function add(stats: Stats, value: Scalar, method: Aggregate) {
  if (value === null) return
  stats.count++
  if (method === 'count') return
  if (typeof value !== 'number') return invalid(`${method} requires a numeric field`)
  stats.sum += value
  stats.min = Math.min(stats.min, value)
  stats.max = Math.max(stats.max, value)
  const delta = value - stats.mean
  stats.mean += delta / stats.count
  stats.m2 += delta * (value - stats.mean)
}

function result(stats: Stats | undefined, method: Aggregate): number | null {
  if (!stats) return null
  if (method === 'count') return stats.count
  if (!stats.count) return null
  if (method === 'average') return stats.mean
  if (method === 'var' || method === 'stdDev') {
    if (stats.count < 2) return null
    const variance = stats.m2 / (stats.count - 1)
    return method === 'var' ? variance : Math.sqrt(variance)
  }
  return stats[method]
}

function headers(spec: PivotSpec, fields: Field[], columns: Axis, title: string): RowSpec[] {
  const rowNames = [...spec.rows]
  const labels = columns.indices.map((i) => fields[i]!.name)
  const lines: Cell[][] = []
  if (!labels.length) lines.push([...rowNames, title])
  else {
    const first: Cell[] = [title]
    first.length = rowNames.length
    // The pivot can have more nested fields than observed combinations.
    const headings = labels.length > columns.tuples.length ? [labels.join(' / ')] : labels
    lines.push([...first, ...headings])
    for (const [level, index] of columns.indices.entries()) {
      const line: Cell[] = level === labels.length - 1 ? [...rowNames] : Array(rowNames.length).fill(null)
      lines.push([...line, ...columns.tuples.map((tuple) => fields[index]!.items[tuple[level]!] ?? '(blank)')])
    }
  }
  const style: CellStyle | string = spec.headerStyle ?? { font: { bold: true, color: 'FFFFFF' }, fill: '24445E' }
  return lines.map((cells) => ({ cells, style, height: 20 }))
}

/** Build both the sheet's visible grid and its native Excel metadata before chart caches are resolved. */
export function preparePivot(
  sheet: SheetSpec,
  sources: readonly SheetSpec[],
  id: number,
  numFmtId: number,
): { spec: SheetSpec; parts: NonNullable<Sheet['pivotParts']> } {
  const spec = sheet.pivot!
  if (sheet.rows?.length || sheet.cells || sheet.merges?.length || sheet.tables?.length || (sheet.startRow ?? 1) !== 1) {
    invalid('needs a dedicated sheet without existing cells, merges or tables')
  }
  if (!spec.rows.length || !Object.hasOwn(titles, spec.aggregate)) invalid('requires a row field and a supported aggregate')
  const source = sources.find((s) => s.name === spec.source) ?? invalid(`source sheet "${spec.source}" is missing`)
  const { fields, indexOf, records } = cache(source)
  const measure = indexOf(spec.value)
  const rowIndices = spec.rows.map(indexOf)
  const colIndices = (spec.columns ?? []).map(indexOf)
  const all = [...rowIndices, ...colIndices, measure]
  if (new Set(all).size !== all.length) invalid('axes and value must refer to distinct fields')
  const rows = axis(rowIndices, records)
  const cols = axis(colIndices, records)
  const width = rowIndices.length + cols.tuples.length
  const height = colIndices.length + 1 + rows.tuples.length
  if (width > 16_384 || width * height > 250_000) invalid('result exceeds 250,000 cells or Excel column limits')
  const title = spec.caption ?? `${titles[spec.aggregate]} of ${spec.value}`
  if (typeof scalar(title) !== 'string' || !title.trim() || title.length > 255) invalid('caption must be 1 to 255 characters')
  const grid = headers(spec, fields, cols, title)
  const stats = new Map<number, Stats>()
  const key = (r: number, c: number) => r * width + c
  for (const record of records) {
    const k = key(rows.position(record), cols.position(record))
    let s = stats.get(k)
    if (!s) {
      s = { count: 0, sum: 0, min: Infinity, max: -Infinity, mean: 0, m2: 0 }
      stats.set(k, s)
    }
    add(s, fields[measure]!.items[record[measure]!]!, spec.aggregate)
  }
  const style = spec.numFmt ? { numFmt: spec.numFmt } : undefined
  for (const [r, tuple] of rows.tuples.entries()) {
    const cells: Cell[] = tuple.map((v, level) => fields[rowIndices[level]!]!.items[v] ?? '(blank)')
    for (let c = 0; c < cols.tuples.length; c++) {
      const value = result(stats.get(key(r, c)), spec.aggregate)
      if (value !== null && !Number.isFinite(value)) invalid('aggregate is outside the supported number range')
      cells.push(style ? { value, style } : value)
    }
    grid.push({ cells })
  }
  const sourceRef = 'A1:' + cellAddress(records.length, fields.length - 1)
  const ref = 'A1:' + cellAddress(height - 1, width - 1)
  const definition = xml(
    `<pivotCacheDefinition xmlns="${xmlns}" xmlns:r="${rels}" r:id="rId1" createdVersion="3" recordCount="${records.length}">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${sourceRef}" sheet="${escape(spec.source)}"/></cacheSource>` +
    `<cacheFields count="${fields.length}">${fields.map(fieldXml).join('')}</cacheFields></pivotCacheDefinition>`,
  )
  const recordXml = records.map((record) => '<r>' + record.map((v) => `<x v="${v}"/>`).join('') + '</r>').join('')
  const entries = xml(`<pivotCacheRecords xmlns="${xmlns}" count="${records.length}">${recordXml}</pivotCacheRecords>`)
  const table = xml(
    `<pivotTableDefinition xmlns="${xmlns}" name="PivotTable${id}" cacheId="${id}" dataCaption="Values" ` +
    'compact="0" compactData="0" outline="0" outlineData="0" rowGrandTotals="0" colGrandTotals="0">' +
    `<location ref="${ref}" firstHeaderRow="1" firstDataRow="${colIndices.length + 1}" firstDataCol="${rowIndices.length}"/>` +
    `<pivotFields count="${fields.length}">${pivotFields(fields, rows, cols, measure)}</pivotFields>` +
    axisXml('row', rows) + axisXml('col', cols) +
    `<dataFields count="1"><dataField name="${escape(title)}" fld="${measure}" subtotal="${spec.aggregate}" numFmtId="${numFmtId}"/></dataFields>` +
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0"/>' +
    '</pivotTableDefinition>',
  )
  return {
    spec: { defaultColumnWidth: 18, ...sheet, rows: grid },
    parts: { id, definition, records: entries, table },
  }
}
