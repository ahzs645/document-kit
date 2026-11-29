/**
 * Charts that read their data from the sheet. Each series names the cell ranges it plots; the builder writes those
 * references and, beside them, the values the ranges hold now (the chart's cache), so the chart is right before
 * Excel recalculates and in a viewer that never does. Line style, markers, a date axis and fixed axis bounds are
 * written as given.
 */
import type { Color } from './style'
import { normalizeColor } from './style'
import { parseRange, quoteSheet, rangeAddress } from './address'

/** How a line is drawn. */
export type LineDash = 'solid' | 'dot' | 'dash' | 'lgDash' | 'dashDot' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDot' | 'sysDashDot'

/** A marker on each point of a line or scatter series. */
export interface MarkerSpec {
  readonly symbol?: 'none' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'star' | 'dot' | 'dash' | 'plus'
  /** 2 to 72. */
  readonly size?: number
  readonly fill?: Color
  readonly border?: Color
}

/** One series: where its values (and categories, and name) are, and how it looks. */
export interface ChartSeriesSpec {
  /** The values' range (`'C2:C40'`, or on another sheet `'Data!C2:C40'`). */
  readonly values: string
  /** The categories' range (x values of a scatter series). */
  readonly categories?: string
  /** The series name: text, or the cell that holds it (`{ ref: 'C1' }`). */
  readonly name?: string | { readonly ref: string }
  readonly color?: Color
  /** The line: its width (points) and dash, or `false` for none (markers only). */
  readonly line?: false | { readonly width?: number; readonly dash?: LineDash; readonly smooth?: boolean }
  readonly marker?: MarkerSpec | false
}

/** An axis: its title, fixed bounds, step, number format and gridlines. */
export interface ChartAxisSpec {
  readonly title?: string
  readonly min?: number
  readonly max?: number
  readonly majorUnit?: number
  readonly numFmt?: string
  readonly gridLines?: boolean
  /** The category axis is a date axis (the categories are dates). */
  readonly date?: boolean
  readonly reverse?: boolean
}

/** A chart, placed like a picture. */
export interface ChartSpec {
  readonly type: 'line' | 'scatter' | 'column' | 'bar' | 'area' | 'pie'
  readonly series: ReadonlyArray<ChartSeriesSpec>
  readonly title?: string
  /** The category (x) axis and the value (y) axis. */
  readonly xAxis?: ChartAxisSpec
  readonly yAxis?: ChartAxisSpec
  readonly legend?: 'right' | 'left' | 'top' | 'bottom' | false
  readonly stacked?: boolean | 'percent'
  /** Placement: from the top-left of `at`, `width` × `height` points (default 480 × 288) or to `to`. */
  readonly at: string
  readonly to?: string
  readonly width?: number
  readonly height?: number
  readonly offset?: { readonly x?: number; readonly y?: number }
  readonly printed?: boolean
}

/** What a range holds now: its cells' values in order, and the first cell's number format. */
export interface RangeData {
  readonly values: ReadonlyArray<number | string | null>
  readonly formatCode?: string
}

/** Context for writing a chart: its own sheet's name, and a way to read a range of the workbook. */
export interface ChartContext {
  readonly sheetName: string
  readonly read: (sheet: string, range: string) => RangeData
}

const esc = (s: string): string =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const X_AXIS = 50010001
const Y_AXIS = 50010002

/** Split `Sheet!A1:B2` (or `'My sheet'!A1:B2`) into its sheet and range; a bare range is on `own`. */
export function splitRef(ref: string, own: string): { sheet: string; range: string } {
  const bang = ref.lastIndexOf('!')
  if (bang < 0) return { sheet: own, range: ref }
  let sheet = ref.slice(0, bang)
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'")
  return { sheet, range: ref.slice(bang + 1) }
}

function absRef(sheet: string, range: string): string {
  return `${quoteSheet(sheet)}!${rangeAddress(parseRange(range.replace(/\$/g, '')), true)}`
}

function numCache(data: RangeData, formatCode?: string): string {
  const pts = data.values
    .map((v, i) => (typeof v === 'number' ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : ''))
    .join('')
  return (
    `<c:numCache><c:formatCode>${esc(formatCode ?? data.formatCode ?? 'General')}</c:formatCode>` +
    `<c:ptCount val="${data.values.length}"/>${pts}</c:numCache>`
  )
}

function strCache(data: RangeData): string {
  const pts = data.values
    .map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${esc(String(v))}</c:v></c:pt>`))
    .join('')
  return `<c:strCache><c:ptCount val="${data.values.length}"/>${pts}</c:strCache>`
}

function numRef(ref: string, ctx: ChartContext, formatCode?: string): string {
  const { sheet, range } = splitRef(ref, ctx.sheetName)
  return `<c:numRef><c:f>${esc(absRef(sheet, range))}</c:f>${numCache(ctx.read(sheet, range), formatCode)}</c:numRef>`
}

function catRef(ref: string, ctx: ChartContext, numeric: boolean, formatCode?: string): string {
  const { sheet, range } = splitRef(ref, ctx.sheetName)
  const data = ctx.read(sheet, range)
  const allNumbers = data.values.every((v) => v === null || typeof v === 'number')
  if (numeric || allNumbers) {
    return `<c:numRef><c:f>${esc(absRef(sheet, range))}</c:f>${numCache(data, formatCode)}</c:numRef>`
  }
  return `<c:strRef><c:f>${esc(absRef(sheet, range))}</c:f>${strCache(data)}</c:strRef>`
}

function txXml(name: ChartSeriesSpec['name'], ctx: ChartContext): string {
  if (name === undefined) return ''
  if (typeof name === 'string') return `<c:tx><c:v>${esc(name)}</c:v></c:tx>`
  const { sheet, range } = splitRef(name.ref, ctx.sheetName)
  return `<c:tx><c:strRef><c:f>${esc(absRef(sheet, range))}</c:f>${strCache(ctx.read(sheet, range))}</c:strRef></c:tx>`
}

function solid(color: string): string {
  return `<a:solidFill><a:srgbClr val="${normalizeColor(color)}"/></a:solidFill>`
}

function seriesSpPr(s: ChartSeriesSpec, kind: ChartSpec['type']): string {
  const lineLike = kind === 'line' || kind === 'scatter'
  if (!lineLike) return s.color !== undefined ? `<c:spPr>${solid(s.color)}</c:spPr>` : ''
  if (s.line === false) return '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
  const width = s.line?.width
  const dash = s.line?.dash
  if (s.color === undefined && width === undefined && dash === undefined) return ''
  return (
    `<c:spPr><a:ln${width !== undefined ? ` w="${Math.round(width * 12700)}"` : ''} cap="rnd">` +
    (s.color !== undefined ? solid(s.color) : '') +
    (dash !== undefined ? `<a:prstDash val="${dash}"/>` : '') +
    '<a:round/></a:ln></c:spPr>'
  )
}

function markerXml(m: MarkerSpec | false | undefined, color: string | undefined): string {
  if (m === undefined) return ''
  if (m === false || m.symbol === 'none') return '<c:marker><c:symbol val="none"/></c:marker>'
  const fill = m.fill ?? color
  const border = m.border ?? color
  const spPr =
    fill !== undefined || border !== undefined
      ? `<c:spPr>${fill !== undefined ? solid(fill) : ''}${border !== undefined ? `<a:ln w="9525">${solid(border)}</a:ln>` : ''}</c:spPr>`
      : ''
  return (
    '<c:marker>' +
    `<c:symbol val="${m.symbol ?? 'circle'}"/>` +
    (m.size !== undefined ? `<c:size val="${Math.max(2, Math.min(72, Math.round(m.size)))}"/>` : '') +
    spPr +
    '</c:marker>'
  )
}

function titleXml(text: string | undefined, size = 1400): string {
  if (!text) return ''
  return (
    '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>' +
    `<a:p><a:pPr><a:defRPr sz="${size}" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="${size}" b="1"/><a:t>${esc(text)}</a:t></a:r></a:p>` +
    '</c:rich></c:tx><c:overlay val="0"/></c:title>'
  )
}

function scalingXml(a: ChartAxisSpec | undefined): string {
  return (
    `<c:scaling><c:orientation val="${a?.reverse ? 'maxMin' : 'minMax'}"/>` +
    (a?.max !== undefined ? `<c:max val="${a.max}"/>` : '') +
    (a?.min !== undefined ? `<c:min val="${a.min}"/>` : '') +
    '</c:scaling>'
  )
}

function axisCommon(id: number, a: ChartAxisSpec | undefined, pos: string, gridDefault: boolean, numFmt?: string): string {
  const fmt = a?.numFmt ?? numFmt
  return (
    `<c:axId val="${id}"/>` +
    scalingXml(a) +
    '<c:delete val="0"/>' +
    `<c:axPos val="${pos}"/>` +
    ((a?.gridLines ?? gridDefault) ? '<c:majorGridlines/>' : '') +
    titleXml(a?.title, 1000) +
    (fmt !== undefined ? `<c:numFmt formatCode="${esc(fmt)}" sourceLinked="0"/>` : '') +
    '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
  )
}

/** The chart part (`xl/charts/chartN.xml`) for a chart description. */
export function chartXml(spec: ChartSpec, ctx: ChartContext): string {
  const kind = spec.type
  const isPie = kind === 'pie'
  const isScatter = kind === 'scatter'
  const dateAxis = spec.xAxis?.date === true && !isScatter && !isPie
  const catFormat = dateAxis ? (spec.xAxis?.numFmt ?? 'yyyy-mm-dd') : undefined

  const series = spec.series
    .map((s, i) => {
      const head = `<c:idx val="${i}"/><c:order val="${i}"/>` + txXml(s.name, ctx) + seriesSpPr(s, kind)
      const lineLike = kind === 'line' || isScatter
      const marker = lineLike ? markerXml(s.marker, s.color) : ''
      if (isScatter) {
        return (
          `<c:ser>${head}${marker}` +
          (s.categories !== undefined ? `<c:xVal>${numRef(s.categories, ctx)}</c:xVal>` : '') +
          `<c:yVal>${numRef(s.values, ctx)}</c:yVal>` +
          `<c:smooth val="${s.line !== false && s.line?.smooth ? 1 : 0}"/></c:ser>`
        )
      }
      const cat = s.categories !== undefined ? `<c:cat>${catRef(s.categories, ctx, dateAxis, catFormat)}</c:cat>` : ''
      const tail = kind === 'line' ? `<c:smooth val="${s.line !== false && s.line?.smooth ? 1 : 0}"/>` : ''
      const invert = kind === 'column' || kind === 'bar' ? '<c:invertIfNegative val="0"/>' : ''
      return `<c:ser>${head}${invert}${marker}${cat}<c:val>${numRef(s.values, ctx)}</c:val>${tail}</c:ser>`
    })
    .join('')

  const grouping = spec.stacked === 'percent' ? 'percentStacked' : spec.stacked ? 'stacked' : kind === 'line' || kind === 'area' ? 'standard' : 'clustered'
  const axIds = `<c:axId val="${X_AXIS}"/><c:axId val="${Y_AXIS}"/>`
  let group: string
  switch (kind) {
    case 'line':
      group = `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}<c:marker val="1"/>${axIds}</c:lineChart>`
      break
    case 'scatter':
      group = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}${axIds}</c:scatterChart>`
      break
    case 'area':
      group = `<c:areaChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${axIds}</c:areaChart>`
      break
    case 'pie':
      group = `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`
      break
    default:
      group =
        `<c:barChart><c:barDir val="${kind === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}` +
        `<c:gapWidth val="150"/>${spec.stacked ? '<c:overlap val="100"/>' : ''}${axIds}</c:barChart>`
  }

  const xPos = kind === 'bar' ? 'l' : 'b'
  const yPos = kind === 'bar' ? 'b' : 'l'
  let axes = ''
  if (!isPie) {
    const x = spec.xAxis
    const xAxis = isScatter
      ? `<c:valAx>${axisCommon(X_AXIS, x, xPos, false)}<c:crossAx val="${Y_AXIS}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>` +
        (x?.majorUnit !== undefined ? `<c:majorUnit val="${x.majorUnit}"/>` : '') +
        '</c:valAx>'
      : dateAxis
        ? `<c:dateAx>${axisCommon(X_AXIS, x, xPos, false, catFormat)}<c:crossAx val="${Y_AXIS}"/><c:crosses val="autoZero"/>` +
          '<c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="days"/>' +
          (x?.majorUnit !== undefined ? `<c:majorUnit val="${x.majorUnit}"/><c:majorTimeUnit val="days"/>` : '') +
          '</c:dateAx>'
        : `<c:catAx>${axisCommon(X_AXIS, x, xPos, false)}<c:crossAx val="${Y_AXIS}"/><c:crosses val="autoZero"/>` +
          '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
    const y = spec.yAxis
    const yAxis =
      `<c:valAx>${axisCommon(Y_AXIS, y, yPos, true)}<c:crossAx val="${X_AXIS}"/><c:crosses val="autoZero"/>` +
      `<c:crossBetween val="${isScatter ? 'midCat' : 'between'}"/>` +
      (y?.majorUnit !== undefined ? `<c:majorUnit val="${y.majorUnit}"/>` : '') +
      '</c:valAx>'
    axes = xAxis + yAxis
  }

  const legendPos = { right: 'r', left: 'l', top: 't', bottom: 'b' } as const
  const legend =
    spec.legend === false
      ? ''
      : `<c:legend><c:legendPos val="${legendPos[spec.legend ?? 'right']}"/><c:overlay val="0"/></c:legend>`

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">` +
    '<c:roundedCorners val="0"/>' +
    '<c:chart>' +
    titleXml(spec.title) +
    `<c:autoTitleDeleted val="${spec.title ? 0 : 1}"/>` +
    `<c:plotArea><c:layout/>${group}${axes}</c:plotArea>` +
    legend +
    '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>' +
    '</c:chart>' +
    '</c:chartSpace>'
  )
}
