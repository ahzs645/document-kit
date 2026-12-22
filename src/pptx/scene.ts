/**
 * Reads one drawn page as the things a slide holds: text, shapes, pictures and named groups. Anything Office cannot
 * draw itself (a mask, a filter, a clip through a curve) becomes one picture of that part, never of the whole page.
 */
import { imageInfo } from '../model/image'
import {
  IDENTITY, at, boundsOf, contains, corners, decompose, flatten, grow, intersect, multiply, numbers, parsePath, parseTransform, transformPath, union,
  type Box, type Matrix, type Segment,
} from './geometry'
import { decode, descendants, elements, parseSvg, serialize, type SvgNode } from './svg'

export interface Paint { hex: string; alpha: number }
export interface Gradient { angle: number; stops: Array<Paint & { offset: number }> }
export interface Line { paint: Paint; width: number; dash: number[]; cap: 'flat' | 'rnd' | 'sq'; join: 'miter' | 'round' | 'bevel' }
export interface Run { text: string; family: string; size: number; bold: boolean; italic: boolean; paint: Paint; tracking: number; highlight?: string }
export interface TextItem {
  type: 'text'
  /** Paragraphs, each with the space above it in points beyond the usual line spacing. */
  paragraphs: Array<{ runs: Run[]; before: number }>
  /** The first baseline, where the anchor puts it; in points on the slide, before any turn. */
  x: number; y: number
  align: 'l' | 'ctr' | 'r'
  /** The drawn width, and whether the text wraps in it. */
  width: number | null; wraps: boolean
  /** Baseline to baseline, or null for a single line. */
  leading: number | null
  lines: number
  rotate: number
  text: string
}
export interface ShapeItem {
  type: 'shape'
  geometry: { kind: 'rect'; radius: number } | { kind: 'ellipse' } | { kind: 'line'; flip: boolean } | { kind: 'path'; path: Segment[]; evenOdd: boolean }
  box: Box; rotate: number
  fill: Paint | Gradient | null; line: Line | null
  label?: string
}
export interface PictureItem {
  type: 'picture'; box: Box; rotate: number; radius: number
  source: { bytes: Uint8Array; format: 'png' | 'jpeg'; crop?: { left: number; top: number; right: number; bottom: number } } | { svg: string }
  label?: string
}
export interface GroupItem { type: 'group'; label: string; items: Array<ShapeItem | PictureItem>; box: Box }
export type Item = TextItem | ShapeItem | PictureItem | GroupItem
export interface Scene { background: Paint | null; items: Item[] }

interface State {
  matrix: Matrix
  props: Record<string, string>
  alpha: number
  clip: Box | null
  /** Set while the drawn parts are already in a picture and only the words are still wanted. */
  wordsOnly: boolean
}
type Leaf = Exclude<Item, GroupItem>

const INHERITED = ['fill', 'fill-opacity', 'fill-rule', 'stroke', 'stroke-width', 'stroke-opacity', 'stroke-dasharray', 'stroke-linecap', 'stroke-linejoin', 'color', 'font-family', 'font-size', 'font-weight', 'font-style', 'letter-spacing', 'text-anchor', 'visibility']
const SHAPES = new Set(['path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon'])
const SILENT = new Set(['title', 'desc', 'metadata', 'defs', 'clipPath', 'linearGradient', 'radialGradient', 'pattern', 'mask', 'filter', 'symbol', 'marker', 'style', 'script'])
const NAMES: Record<string, string> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', gray: '808080', grey: '808080', silver: 'C0C0C0', yellow: 'FFFF00', orange: 'FFA500', navy: '000080' }

const styleOf = (node: SvgNode): Record<string, string> => Object.fromEntries((node.attrs.style ?? '').split(';').map(rule => rule.split(/:(.*)/s).slice(0, 2).map(part => part.trim())).filter((pair): pair is [string, string] => pair.length === 2 && Boolean(pair[0])))
const own = (node: SvgNode, key: string) => styleOf(node)[key] ?? node.attrs[key]
const reference = (value: string | undefined) => /url\(\s*['"]?#([^'")]+)/.exec(value ?? '')?.[1]
const px = (value: string | undefined, fallback = 0) => { const n = parseFloat(value ?? ''); return Number.isFinite(n) ? n : fallback }

/** A CSS colour, or null for none; undefined when it is not one this reader knows. */
export function parseColour(value: string | undefined, current = '#000000'): Paint | null | undefined {
  const text = (value ?? '').trim().toLowerCase()
  if (!text || text === 'none' || text === 'transparent') return null
  if (text === 'currentcolor') return parseColour(current === 'currentcolor' ? '#000000' : current)
  const hex = /^#([\da-f]{3,8})$/.exec(text)?.[1]
  if (hex && [3, 4, 6, 8].includes(hex.length)) {
    const full = hex.length < 6 ? [...hex].map(digit => digit + digit).join('') : hex
    return { hex: full.slice(0, 6).toUpperCase(), alpha: full.length === 8 ? parseInt(full.slice(6), 16) / 255 : 1 }
  }
  const rgb = /^rgba?\(([^)]+)\)$/.exec(text)?.[1]
  if (rgb) {
    const parts = rgb.split(/[\s,/]+/).filter(Boolean)
    const channel = (part: string) => Math.round(Math.min(255, Math.max(0, part.endsWith('%') ? parseFloat(part) * 2.55 : parseFloat(part)))).toString(16).padStart(2, '0')
    if (parts.length < 3 || parts.slice(0, 3).some(part => Number.isNaN(parseFloat(part)))) return undefined
    return { hex: parts.slice(0, 3).map(channel).join('').toUpperCase(), alpha: parts[3] ? parseFloat(parts[3]) / (parts[3].endsWith('%') ? 100 : 1) : 1 }
  }
  return NAMES[text] ? { hex: NAMES[text], alpha: 1 } : undefined
}

/** The outline of a basic shape in its own units, and what it simply is. */
function outline(node: SvgNode): { path: Segment[]; simple?: { kind: 'rect' | 'ellipse'; box: Box; radius: number } } {
  const n = (key: string) => px(node.attrs[key])
  if (node.tag === 'path') return { path: parsePath(node.attrs.d ?? '') }
  if (node.tag === 'line') return { path: [{ type: 'M', x: n('x1'), y: n('y1') }, { type: 'L', x: n('x2'), y: n('y2') }] }
  if (node.tag === 'polyline' || node.tag === 'polygon') {
    const list = numbers(node.attrs.points)
    const path: Segment[] = []
    for (let i = 0; i + 1 < list.length; i += 2) path.push({ type: i ? 'L' : 'M', x: list[i]!, y: list[i + 1]! })
    return { path: node.tag === 'polygon' && path.length ? [...path, { type: 'Z' }] : path }
  }
  if (node.tag === 'rect') {
    const box = { x: n('x'), y: n('y'), width: n('width'), height: n('height') }
    const radius = Math.min(px(node.attrs.rx ?? node.attrs.ry), box.width / 2, box.height / 2)
    const { x, y, width: w, height: h } = box
    const r = radius
    const d = r ? `M${x + r} ${y}H${x + w - r}A${r} ${r} 0 0 1 ${x + w} ${y + r}V${y + h - r}A${r} ${r} 0 0 1 ${x + w - r} ${y + h}H${x + r}A${r} ${r} 0 0 1 ${x} ${y + h - r}V${y + r}A${r} ${r} 0 0 1 ${x + r} ${y}Z` : `M${x} ${y}H${x + w}V${y + h}H${x}Z`
    return { path: w > 0 && h > 0 ? parsePath(d) : [], simple: { kind: 'rect', box, radius } }
  }
  const [rx, ry] = node.tag === 'circle' ? [n('r'), n('r')] : [n('rx'), n('ry')]
  const [cx, cy] = [n('cx'), n('cy')]
  return { path: rx > 0 && ry > 0 ? parsePath(`M${cx - rx} ${cy}A${rx} ${ry} 0 1 1 ${cx + rx} ${cy}A${rx} ${ry} 0 1 1 ${cx - rx} ${cy}Z`) : [], simple: { kind: 'ellipse', box: { x: cx - rx, y: cy - ry, width: 2 * rx, height: 2 * ry }, radius: 0 } }
}

/** How an inner `<svg>` or a page fits its view box: the matrix for what is inside, and its viewport. */
function viewport(node: SvgNode, width: number, height: number, x = 0, y = 0): { matrix: Matrix; box: Box } {
  const box = { x, y, width, height }
  const [vx, vy, vw, vh] = numbers(node.attrs.viewBox)
  if (!vw || !vh) return { matrix: [1, 0, 0, 1, x, y], box }
  const rule = node.attrs.preserveAspectRatio ?? 'xMidYMid meet'
  let [sx, sy] = [width / vw, height / vh]
  if (!rule.includes('none')) sx = sy = rule.includes('slice') ? Math.max(sx, sy) : Math.min(sx, sy)
  const place = (axis: string, room: number) => (rule.includes(`${axis}Min`) ? 0 : rule.includes(`${axis}Max`) ? room : room / 2)
  return { matrix: [sx, 0, 0, sy, x + place('x', width - vw * sx) - vx! * sx, y + place('Y', height - vh * sy) - vy! * sy], box }
}

/** Lengths in per cent become numbers, measured against the `<svg>` they are in. */
function resolvePercent(node: SvgNode, width: number, height: number): void {
  const base = (key: string) => (/^(x|width|cx|rx|x1|x2)$/.test(key) ? width : /^(y|height|cy|ry|y1|y2)$/.test(key) ? height : Math.hypot(width, height) / Math.SQRT2)
  if (!/^(linearGradient|radialGradient|pattern|mask|filter|clipPath|marker|stop)$/.test(node.tag)) for (const key of ['x', 'y', 'width', 'height', 'cx', 'cy', 'r', 'rx', 'ry', 'x1', 'y1', 'x2', 'y2']) {
    if (node.attrs[key]?.trim().endsWith('%')) node.attrs[key] = String((parseFloat(node.attrs[key]!) / 100) * base(key))
  }
  if (node.tag === 'svg') {
    const [, , w, h] = numbers(node.attrs.viewBox)
    ;[width, height] = [w || px(node.attrs.width, width), h || px(node.attrs.height, height)]
  }
  for (const child of elements(node)) resolvePercent(child, width, height)
}

export function readScene(svg: string, width: number, height: number): Scene {
  const root = parseSvg(svg)
  resolvePercent(root, width, height)
  const page: Box = { x: 0, y: 0, width, height }
  const byId = new Map<string, SvgNode>()
  for (const node of descendants(root)) if (node.attrs.id) byId.set(node.attrs.id, node)

  const enter = (node: SvgNode, state: State): State => {
    const style = styleOf(node)
    const props = { ...state.props }
    for (const key of INHERITED) { const value = style[key] ?? node.attrs[key]; if (value != null && value !== 'inherit') props[key] = value }
    if (props.color?.toLowerCase() === 'currentcolor') props.color = state.props.color ?? '#000000'
    const opacity = own(node, 'opacity')
    return { ...state, props, matrix: multiply(state.matrix, parseTransform(node.attrs.transform)), alpha: state.alpha * (opacity == null ? 1 : px(opacity, 1)) }
  }

  const gradientOf = (id: string, alpha: number): Gradient | null => {
    const node = byId.get(id)
    if (node?.tag !== 'linearGradient' || node.attrs.gradientUnits === 'userSpaceOnUse' || node.attrs.href || node.attrs['xlink:href'] || (node.attrs.spreadMethod ?? 'pad') !== 'pad') return null
    const share = (value: string | undefined, fallback: number) => (value == null ? fallback : value.endsWith('%') ? parseFloat(value) / 100 : parseFloat(value))
    const turn = parseTransform(node.attrs.gradientTransform)
    const [x1, y1] = at(turn, share(node.attrs.x1, 0), share(node.attrs.y1, 0))
    const [x2, y2] = at(turn, share(node.attrs.x2, 1), share(node.attrs.y2, 0))
    const stops = elements(node).filter(stop => stop.tag === 'stop').map(stop => {
      const paint = parseColour(own(stop, 'stop-color') ?? '#000000')
      return paint ? { ...paint, alpha: paint.alpha * px(own(stop, 'stop-opacity'), 1) * alpha, offset: Math.min(1, Math.max(0, share(stop.attrs.offset, 0))) } : null
    })
    if (stops.length < 2 || stops.some(stop => !stop)) return null
    return { angle: ((Math.atan2(y2 - y1, x2 - x1) * 180) / Math.PI + 360) % 360, stops: stops as Gradient['stops'] }
  }

  /** The box a node covers on the slide, words left out; null when it draws nothing. */
  const extent = (node: SvgNode, outer: State): Box | null => {
    if (SILENT.has(node.tag) || node.tag === 'text' || own(node, 'display') === 'none') return null
    const state = enter(node, outer)
    let box: Box | null
    if (SHAPES.has(node.tag)) {
      box = boundsOf(flatten(transformPath(outline(node).path, state.matrix)))
      const stroke = parseColour(state.props.stroke, state.props.color)
      if (box && stroke !== null) box = grow(box, (px(state.props['stroke-width'], 1) * Math.sqrt(Math.abs(state.matrix[0] * state.matrix[3] - state.matrix[1] * state.matrix[2]))) / 2)
    } else if (node.tag === 'image') box = boundsOf(corners({ x: px(node.attrs.x), y: px(node.attrs.y), width: px(node.attrs.width), height: px(node.attrs.height) }, state.matrix))
    else if (node.tag === 'use') {
      const target = byId.get((node.attrs.href ?? node.attrs['xlink:href'] ?? '').replace(/^#/, ''))
      const moved = { ...state, matrix: multiply(state.matrix, [1, 0, 0, 1, px(node.attrs.x), px(node.attrs.y)]) }
      box = target ? union(target.tag === 'symbol' ? elements(target).map(child => extent(child, enter(target, moved))) : [extent(target, moved)]) : null
    } else {
      let inner = state
      let frame: Box | null = null
      if (node.tag === 'svg') {
        const view = viewport(node, px(node.attrs.width, 0), px(node.attrs.height, 0), px(node.attrs.x), px(node.attrs.y))
        inner = { ...state, matrix: multiply(state.matrix, view.matrix) }
        if (own(node, 'overflow') !== 'visible') frame = boundsOf(corners(view.box, state.matrix))
      }
      box = union(elements(node).map(child => extent(child, inner)))
      if (box && frame) box = intersect(box, frame)
    }
    const clip = clipOf(node, state)
    return box && clip?.box ? intersect(box, clip.box) : box
  }

  /** What a node is clipped to: a plain box (with its corner), or something a slide cannot clip to. */
  const clipOf = (node: SvgNode, state: State): { box: Box | null; radius: number; plain: boolean } | null => {
    const id = reference(own(node, 'clip-path'))
    if (!id) return null
    const clip = byId.get(id)
    if (!clip) return null
    const parts = elements(clip)
    const matrix = multiply(state.matrix, parseTransform(clip.attrs.transform))
    const box = union(parts.map(part => boundsOf(flatten(transformPath(outline(part).path, multiply(matrix, parseTransform(part.attrs.transform)))))))
    const only = parts.length === 1 ? parts[0]! : null
    const turned = only && decompose(multiply(matrix, parseTransform(only.attrs.transform)))
    const plain = Boolean(only?.tag === 'rect' && turned && Math.abs(turned.rotate % 90) < 0.01 && clip.attrs.clipPathUnits !== 'objectBoundingBox')
    return { box: clip.attrs.clipPathUnits === 'objectBoundingBox' ? null : box, radius: plain ? px(only!.attrs.rx ?? only!.attrs.ry) * turned!.sx : 0, plain }
  }

  /** One picture of a node, drawn by the caller's renderer; its words are left out unless they belong to it. */
  const picture = (node: SvgNode, outer: State, keepWords: boolean, box = extent(node, outer)): PictureItem | null => {
    const seen = box && intersect(intersect(box, page) ?? { x: 0, y: 0, width: 0, height: 0 }, outer.clip ?? page)
    if (!seen) return null
    const skip = (entry: SvgNode) => SILENT.has(entry.tag) || (entry.tag === 'text' && !keepWords)
    const body = serialize(node, skip)
    const wanted = new Set<SvgNode>()
    const collect = (text: string) => {
      for (const [, a, b] of text.matchAll(/url\(\s*['"]?#([^'")]+)|href="#([^"]+)"/g)) {
        const target = byId.get((a ?? b)!)
        if (target && !wanted.has(target)) { wanted.add(target); collect(serialize(target)) }
      }
    }
    collect(body)
    const styles = [...descendants(node)].filter(entry => entry.tag === 'style')
    const props = Object.entries(outer.props).filter(([key]) => key !== 'visibility').map(([key, value]) => ` ${key}="${value.replace(/"/g, '&quot;')}"`).join('')
    const n = (value: number) => +value.toFixed(3)
    return {
      type: 'picture', box: seen, rotate: 0, radius: 0,
      ...(node.attrs['data-name'] ? { label: decode(node.attrs['data-name']) } : {}),
      source: { svg: `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${n(seen.width)}" height="${n(seen.height)}" viewBox="${[seen.x, seen.y, seen.width, seen.height].map(n).join(' ')}"><defs>${[...wanted, ...styles].map(entry => serialize(entry)).join('')}</defs><g transform="matrix(${outer.matrix.map(value => +value.toFixed(6)).join(' ')})"${outer.alpha < 1 ? ` opacity="${n(outer.alpha)}"` : ''}${props}>${body}</g></svg>` },
    }
  }

  const shape = (node: SvgNode, state: State): ShapeItem | 'picture' | null => {
    const { props, matrix, alpha } = state
    const { path, simple } = outline(node)
    if (!path.length) return null
    const fillId = reference(props.fill)
    const fill = fillId ? gradientOf(fillId, alpha * px(props['fill-opacity'], 1)) ?? undefined : parseColour(props.fill ?? '#000000', props.color)
    const stroke = reference(props.stroke) ? undefined : parseColour(props.stroke, props.color)
    if (fill === undefined || stroke === undefined) return 'picture'
    const scale = Math.sqrt(Math.abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]))
    const strokeWidth = px(props['stroke-width'], 1)
    const [capName, joinName] = [props['stroke-linecap'], props['stroke-linejoin']]
    const line: Line | null = stroke && strokeWidth > 0 ? {
      paint: { hex: stroke.hex, alpha: stroke.alpha * alpha * px(props['stroke-opacity'], 1) }, width: strokeWidth * scale,
      dash: props['stroke-dasharray'] && props['stroke-dasharray'] !== 'none' ? numbers(props['stroke-dasharray']).map(value => value * scale) : [],
      cap: capName === 'round' ? 'rnd' : capName === 'square' ? 'sq' : 'flat', join: joinName === 'round' || joinName === 'bevel' ? joinName : 'miter',
    } : null
    const paint = fill && 'hex' in fill ? { hex: fill.hex, alpha: fill.alpha * alpha * px(props['fill-opacity'], 1) } : fill
    if (!paint && !line) return null
    const base = { type: 'shape' as const, fill: paint, line, ...(node.attrs['aria-label'] ? { label: decode(node.attrs['aria-label']) } : {}) }
    const turned = decompose(matrix)
    if (simple && turned && (simple.kind === 'ellipse' || !simple.radius || Math.abs(turned.sx - Math.abs(turned.sy)) < turned.sx * 0.01)) {
      const [cx, cy] = at(matrix, simple.box.x + simple.box.width / 2, simple.box.y + simple.box.height / 2)
      let [w, h, rotate] = [simple.box.width * turned.sx, simple.box.height * Math.abs(turned.sy), turned.rotate]
      const quarter = Math.round(rotate / 90)
      if (Math.abs(rotate - quarter * 90) < 0.01) { if (quarter % 2) [w, h] = [h, w]; rotate = 0 }
      const box = { x: cx - w / 2, y: cy - h / 2, width: w, height: h }
      // A plain filled box may be cut to its clip; anything else that is cut was made a picture already.
      const seen = state.clip && simple.kind === 'rect' && !simple.radius && !rotate ? intersect(box, state.clip) : box
      return seen && { ...base, geometry: simple.kind === 'rect' ? { kind: 'rect', radius: simple.radius * turned.sx } : { kind: 'ellipse' }, box: seen, rotate }
    }
    const drawn = transformPath(path, matrix)
    const [a, b] = drawn
    if (drawn.length === 2 && a!.type === 'M' && b!.type === 'L') {
      if (!line) return null
      const box = { x: Math.min(a!.x, b!.x), y: Math.min(a!.y, b!.y), width: Math.abs(a!.x - b!.x), height: Math.abs(a!.y - b!.y) }
      return { ...base, fill: null, geometry: { kind: 'line', flip: (b!.x - a!.x) * (b!.y - a!.y) < 0 }, box, rotate: 0 }
    }
    return { ...base, geometry: { kind: 'path', path: drawn, evenOdd: props['fill-rule'] === 'evenodd' }, box: boundsOf(flatten(drawn))!, rotate: 0 }
  }

  const image = (node: SvgNode, state: State): PictureItem | 'picture' | null => {
    const data = /^data:([^;,]+)[^,]*?(;base64)?,(.*)$/s.exec(decode(node.attrs.href ?? node.attrs['xlink:href'] ?? ''))
    if (!data) throw new Error('document-kit: a slide picture must carry its own data, not a link')
    const turned = decompose(state.matrix)
    if (!data[2] || !/^image\/(png|jpe?g)$/i.test(data[1]!) || !turned || turned.sy < 0 || Math.abs(turned.rotate) > 0.01) return 'picture'
    const bytes = Uint8Array.from(atob(data[3]!.replace(/\s+/g, '')), char => char.charCodeAt(0))
    const info = imageInfo(bytes)
    if (!info) return 'picture'
    const [x, y] = at(state.matrix, px(node.attrs.x), px(node.attrs.y))
    const frame = { x, y, width: px(node.attrs.width) * turned.sx, height: px(node.attrs.height) * turned.sy }
    const rule = node.attrs.preserveAspectRatio ?? 'xMidYMid meet'
    let [w, h] = [frame.width, frame.height]
    if (!rule.includes('none')) { const scale = (rule.includes('slice') ? Math.max : Math.min)(w / info.width, h / info.height); [w, h] = [info.width * scale, info.height * scale] }
    const place = (axis: string, room: number) => (rule.includes(`${axis}Min`) ? 0 : rule.includes(`${axis}Max`) ? room : room / 2)
    const full = { x: frame.x + place('x', frame.width - w), y: frame.y + place('Y', frame.height - h), width: w, height: h }
    const framed = intersect(full, frame)
    const seen = framed && (state.clip ? intersect(framed, state.clip) : framed)
    if (!seen || !w || !h) return null
    const crop = { left: (seen.x - full.x) / w, top: (seen.y - full.y) / h, right: (full.x + w - seen.x - seen.width) / w, bottom: (full.y + h - seen.y - seen.height) / h }
    const label = node.attrs['aria-label'] ?? node.attrs['data-name']
    return { type: 'picture', box: seen, rotate: 0, radius: 0, source: { bytes, format: info.format === 'png' ? 'png' : 'jpeg', crop }, ...(label ? { label: decode(label) } : {}) }
  }

  const words = (node: SvgNode, state: State): TextItem | null => {
    const turned = decompose(state.matrix)
    if (!turned || state.props.visibility === 'hidden') return null
    const scale = Math.abs(turned.sy)
    const kept = own(node, 'white-space') === 'pre' || node.attrs['xml:space'] === 'preserve'
    interface Row { x: number; y: number; runs: Run[]; soft: boolean }
    const rows: Row[] = []
    let [x, y] = [px(node.attrs.x), px(node.attrs.y)]
    const start = (soft: boolean) => rows.push({ x, y, runs: [], soft })
    const walk = (entry: SvgNode, outer: State) => {
      for (const child of entry.children) {
        if (typeof child === 'string') {
          const text = kept ? decode(child).replace(/[\t\r\n]/g, ' ') : decode(child).replace(/\s+/g, ' ')
          if (!text || (text === ' ' && !rows.at(-1)?.runs.length)) continue
          if (!rows.length) start(false)
          const { props } = outer
          const paint = parseColour(props.fill ?? '#000000', props.color) ?? { hex: '000000', alpha: 1 }
          const size = px(props['font-size'], 16)
          const spacing = props['letter-spacing'] ?? ''
          const weight = props['font-weight'] ?? '400'
          const highlight = parseColour(entry.attrs['data-highlight'])
          rows.at(-1)!.runs.push({
            text, family: (props['font-family'] ?? 'sans-serif').split(',')[0]!.trim().replace(/^(['"]|&quot;|&apos;)|(['"]|&quot;|&apos;)$/g, ''), size: size * scale,
            bold: weight === 'bold' || px(weight, 400) >= 600, italic: /italic|oblique/.test(props['font-style'] ?? ''),
            paint: { hex: paint.hex, alpha: paint.alpha * outer.alpha * px(props['fill-opacity'], 1) },
            tracking: (spacing.endsWith('em') ? parseFloat(spacing) * size : px(spacing)) * scale, ...(highlight ? { highlight: highlight.hex } : {}),
          })
        } else if (child.tag === 'tspan') {
          if (child.attrs.x != null || child.attrs.y != null || child.attrs.dy != null) {
            if (child.attrs.x != null) x = px(child.attrs.x)
            y = (child.attrs.y != null ? px(child.attrs.y) : y) + px(child.attrs.dy)
            start(child.attrs['data-wrap'] === 'soft')
          }
          walk(child, enter(child, outer))
        }
      }
    }
    walk(node, state)
    const filled = rows.filter(row => row.runs.some(run => run.text.trim()))
    const first = filled[0]
    if (!first) return null
    const gaps = filled.slice(1).map((row, index) => row.y - filled[index]!.y)
    const leading = node.attrs['data-leading'] ? px(node.attrs['data-leading']) : gaps.length ? Math.min(...gaps) : null
    const paragraphs: TextItem['paragraphs'] = []
    filled.forEach((row, index) => {
      if (index && row.soft) {
        const runs = paragraphs.at(-1)!.runs
        const last = runs.at(-1)!
        const next = row.runs[0]!
        if (!/\s$/.test(last.text)) last.text += ' '
        const same = (['family', 'size', 'bold', 'italic', 'tracking', 'highlight'] as const).every(key => last[key] === next[key]) && last.paint.hex === next.paint.hex && last.paint.alpha === next.paint.alpha
        if (same) { last.text += next.text.trimStart(); runs.push(...row.runs.slice(1)) } else runs.push(...row.runs)
      } else paragraphs.push({ runs: row.runs.map(run => ({ ...run })), before: index && leading ? Math.max(0, gaps[index - 1]! - leading) * scale : 0 })
    })
    for (const { runs } of paragraphs) { runs[0]!.text = runs[0]!.text.trimStart(); runs.at(-1)!.text = runs.at(-1)!.text.trimEnd() }
    const anchor = state.props['text-anchor']
    const wrapWidth = node.attrs['data-wrap-width']
    const drawnWidth = wrapWidth ?? node.attrs['data-width']
    const [px0, py0] = at(state.matrix, first.x, first.y)
    return {
      type: 'text', paragraphs, x: px0, y: py0, align: anchor === 'middle' ? 'ctr' : anchor === 'end' ? 'r' : 'l',
      width: drawnWidth ? px(drawnWidth) * turned.sx : null, wraps: wrapWidth != null, leading: filled.length > 1 && leading ? leading * scale : null, lines: filled.length,
      rotate: Math.abs(turned.rotate) < 0.01 ? 0 : turned.rotate, text: paragraphs.map(({ runs }) => runs.map(run => run.text).join('')).join('\n'),
    }
  }

  const boxOf = (item: Leaf): Box => (item.type === 'text' ? { x: item.x, y: item.y, width: 0, height: 0 } : item.type === 'shape' && item.line ? grow(item.box, item.line.width / 2) : item.box)

  const read = (node: SvgNode, outer: State): Item[] => {
    if (SILENT.has(node.tag) || own(node, 'display') === 'none') return []
    const state = enter(node, outer)
    if (node.tag === 'text') { const item = words(node, state); return item ? [item] : [] }
    if (state.props.visibility === 'hidden' && SHAPES.has(node.tag)) return []
    const asPicture = (): Item[] => { const drawn = outer.wordsOnly ? null : picture(node, outer, false); return [...(drawn ? [drawn] : []), ...inside({ ...state, wordsOnly: true })] }
    const inside = (inner: State): Item[] => {
      if (node.tag !== 'svg') return elements(node).flatMap(child => read(child, inner))
      const view = viewport(node, px(node.attrs.width), px(node.attrs.height), px(node.attrs.x), px(node.attrs.y))
      return elements(node).flatMap(child => read(child, { ...inner, matrix: multiply(inner.matrix, view.matrix) }))
    }
    if (node.attrs['data-role'] === 'picture') { const drawn = outer.wordsOnly ? null : picture(node, outer, true); return drawn ? [drawn] : [] }
    if (SHAPES.has(node.tag) || node.tag === 'image') {
      if (outer.wordsOnly) return []
      if (reference(own(node, 'clip-path')) || reference(own(node, 'mask')) || reference(own(node, 'filter')) || styleOf(node)['mix-blend-mode']) return asPicture()
      const item = node.tag === 'image' ? image(node, state) : shape(node, state)
      return item === 'picture' ? asPicture() : item ? [item] : []
    }
    if (node.tag === 'use' || node.tag === 'foreignObject' || reference(own(node, 'mask')) || reference(own(node, 'filter')) || !['', 'normal'].includes(styleOf(node)['mix-blend-mode'] ?? '')) return asPicture()
    if (elements(node).some(child => child.tag === 'style' || (child.tag === 'defs' && elements(child).some(entry => entry.tag === 'style')))) return asPicture()
    if (state.wordsOnly) return inside(state)

    // A clip: free when nothing reaches past it, a cut for plain boxes and photographs, else a picture.
    let clip = clipOf(node, state)
    if (node.tag === 'svg' && own(node, 'overflow') !== 'visible') {
      const frame = boundsOf(corners({ x: px(node.attrs.x), y: px(node.attrs.y), width: px(node.attrs.width), height: px(node.attrs.height) }, state.matrix))!
      const turned = decompose(state.matrix)
      clip = clip ? { ...clip, plain: false } : { box: frame, radius: 0, plain: Boolean(turned && Math.abs(turned.rotate % 90) < 0.01) }
    }
    let items = inside(state)
    if (clip) {
      const drawn = items.flatMap(item => (item.type === 'group' ? item.items : item.type === 'text' ? [] : [item]))
      const safe = clip.box && (clip.radius ? grow(clip.box, -clip.radius * 0.3) : clip.box)
      if (!clip.box || (!clip.plain && drawn.length) || !drawn.every(item => contains(safe!, boxOf(item)))) {
        const cuttable = clip.box && clip.plain && drawn.every(item => contains(safe!, boxOf(item)) || (item.type === 'picture' ? 'bytes' in item.source : item.geometry.kind === 'rect' && !item.geometry.radius && !item.rotate && !item.line))
        if (!cuttable || (clip.radius && drawn.length !== 1)) return asPicture()
        items = inside({ ...state, clip: state.clip ? intersect(state.clip, clip.box!) ?? clip.box! : clip.box! })
        const [only] = items
        if (clip.radius && only?.type === 'picture') only.radius = clip.radius
        if (clip.radius && only?.type === 'shape') only.geometry = { kind: 'rect', radius: clip.radius }
      }
    }
    // See-through parts that overlap would show through one another; drawn as one they do not.
    if (own(node, 'opacity') != null && px(own(node, 'opacity'), 1) < 1) {
      const drawn = items.filter(item => item.type !== 'text')
      const boxes = drawn.map(item => item.box)
      if (drawn.length > 60 || boxes.some((box, index) => boxes.slice(index + 1).some(other => intersect(box, other)))) return asPicture()
    }
    const label = node.attrs['data-name']
    const parts = items.filter((item): item is ShapeItem | PictureItem => item.type === 'shape' || item.type === 'picture')
    if (label && items.length === 1 && parts.length === 1) return [{ ...parts[0]!, label: decode(label) }]
    if (label && parts.length > 1 && parts.length === items.length) return [{ type: 'group', label: decode(label), items: parts, box: union(parts.map(part => part.box))! }]
    return items
  }

  const view = viewport(root, width, height)
  const start = enter(root, { matrix: IDENTITY, props: {}, alpha: 1, clip: null, wordsOnly: false })
  let items = elements(root).flatMap(child => read(child, { ...start, matrix: multiply(view.matrix, start.matrix) }))
  // A plain sheet of colour under everything is the slide's own background.
  let background: Paint | null = null
  for (;;) {
    const first = items[0]
    if (first?.type !== 'shape' || first.geometry.kind !== 'rect' || first.geometry.radius || first.rotate || first.line || !first.fill || !('hex' in first.fill) || first.fill.alpha < 1 || !contains(first.box, page)) break
    background = first.fill
    items = items.slice(1)
  }
  return { background, items }
}
