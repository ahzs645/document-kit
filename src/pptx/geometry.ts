/** Matrices, boxes and SVG path data, in plain numbers. */

/** `[a, b, c, d, e, f]`, as SVG's `matrix()`. */
export type Matrix = readonly [number, number, number, number, number, number]
export interface Box { x: number; y: number; width: number; height: number }
export type Segment =
  | { type: 'M'; x: number; y: number }
  | { type: 'L'; x: number; y: number }
  | { type: 'C'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { type: 'Z' }

export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0]

/** `outer` after `inner`: a point goes through `inner` first. */
export const multiply = (m: Matrix, k: Matrix): Matrix => [
  m[0] * k[0] + m[2] * k[1], m[1] * k[0] + m[3] * k[1],
  m[0] * k[2] + m[2] * k[3], m[1] * k[2] + m[3] * k[3],
  m[0] * k[4] + m[2] * k[5] + m[4], m[1] * k[4] + m[3] * k[5] + m[5],
]
export const at = (m: Matrix, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]
export const numbers = (value: string | undefined): number[] => (value?.match(/[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?/gi) ?? []).map(Number)

const RADIANS = Math.PI / 180

/** An SVG `transform` attribute as one matrix. */
export function parseTransform(value: string | undefined): Matrix {
  let out = IDENTITY
  for (const [, name, list] of value?.matchAll(/([a-zA-Z]+)\s*\(([^)]*)\)/g) ?? []) {
    const [a = 0, b, c] = numbers(list)
    if (name === 'translate') out = multiply(out, [1, 0, 0, 1, a, b ?? 0])
    else if (name === 'scale') out = multiply(out, [a, 0, 0, b ?? a, 0, 0])
    else if (name === 'rotate') {
      const [cos, sin] = [Math.cos(a * RADIANS), Math.sin(a * RADIANS)]
      const [x, y] = [b ?? 0, c ?? 0]
      out = multiply(out, [cos, sin, -sin, cos, x - cos * x + sin * y, y - sin * x - cos * y])
    } else if (name === 'skewX') out = multiply(out, [1, 0, Math.tan(a * RADIANS), 1, 0, 0])
    else if (name === 'skewY') out = multiply(out, [1, Math.tan(a * RADIANS), 0, 1, 0, 0])
    else if (name === 'matrix') {
      const n = numbers(list)
      if (n.length === 6) out = multiply(out, n as unknown as Matrix)
    }
  }
  return out
}

/** A matrix as a turn and a scale, or null when it also slants. `sy` is negative for a mirror. */
export function decompose(m: Matrix): { rotate: number; sx: number; sy: number } | null {
  const sx = Math.hypot(m[0], m[1])
  const sy = Math.hypot(m[2], m[3])
  if (!sx || !sy || Math.abs(m[0] * m[2] + m[1] * m[3]) > sx * sy * 1e-3) return null
  return { rotate: Math.atan2(m[1], m[0]) / RADIANS, sx, sy: m[0] * m[3] - m[1] * m[2] < 0 ? -sy : sy }
}

/** One elliptical arc as cubic curves (SVG 2, appendix B.2.4). */
function arc(x0: number, y0: number, rxIn: number, ryIn: number, turn: number, large: boolean, sweep: boolean, x: number, y: number): Segment[] {
  let [rx, ry] = [Math.abs(rxIn), Math.abs(ryIn)]
  if (!rx || !ry) return [{ type: 'L', x, y }]
  if (x0 === x && y0 === y) return []
  const [cos, sin] = [Math.cos(turn * RADIANS), Math.sin(turn * RADIANS)]
  const [dx, dy] = [(x0 - x) / 2, (y0 - y) / 2]
  const [px, py] = [cos * dx + sin * dy, -sin * dx + cos * dy]
  const grow = (px * px) / (rx * rx) + (py * py) / (ry * ry)
  if (grow > 1) { rx *= Math.sqrt(grow); ry *= Math.sqrt(grow) }
  const under = rx * rx * py * py + ry * ry * px * px
  const k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, (rx * rx * ry * ry - under) / under))
  const [qx, qy] = [k * rx * py / ry, -k * ry * px / rx]
  const [cx, cy] = [cos * qx - sin * qy + (x0 + x) / 2, sin * qx + cos * qy + (y0 + y) / 2]
  const from = Math.atan2((py - qy) / ry, (px - qx) / rx)
  let sweepAngle = Math.atan2((-py - qy) / ry, (-px - qx) / rx) - from
  if (sweep && sweepAngle < 0) sweepAngle += 2 * Math.PI
  if (!sweep && sweepAngle > 0) sweepAngle -= 2 * Math.PI
  const count = Math.max(1, Math.ceil(Math.abs(sweepAngle) / (Math.PI / 2) - 1e-6))
  const step = sweepAngle / count
  const handle = (4 / 3) * Math.tan(step / 4)
  const map: Matrix = [cos * rx, sin * rx, -sin * ry, cos * ry, cx, cy]
  return Array.from({ length: count }, (_, i): Segment => {
    const [a, b] = [from + i * step, from + (i + 1) * step]
    const [x1, y1] = at(map, Math.cos(a) - handle * Math.sin(a), Math.sin(a) + handle * Math.cos(a))
    const [x2, y2] = at(map, Math.cos(b) + handle * Math.sin(b), Math.sin(b) - handle * Math.cos(b))
    const [ex, ey] = i === count - 1 ? [x, y] : at(map, Math.cos(b), Math.sin(b))
    return { type: 'C', x1, y1, x2, y2, x: ex, y: ey }
  })
}

const COUNTS: Record<string, number> = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 }

/** SVG path data as absolute moves, lines and cubic curves. */
export function parsePath(d: string): Segment[] {
  const out: Segment[] = []
  let [x, y, startX, startY, handleX, handleY] = [0, 0, 0, 0, 0, 0]
  let last = ''
  for (const [, letter, body] of d.matchAll(/([MLHVCSQTAZ])([^MLHVCSQTAZ]*)/gi)) {
    let command = letter!.toUpperCase()
    const relative = letter !== command
    const size = COUNTS[command]!
    // An arc's two flags may be written with nothing after them: "a5 5 0 0110 0".
    const list = command === 'A'
      ? [...body!.matchAll(/([-+.\de]+)[\s,]+([-+.\de]+)[\s,]+([-+.\de]+)[\s,]+([01])[\s,]*([01])[\s,]*([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)[\s,]*([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)/gi)].flatMap(match => match.slice(1).map(Number))
      : numbers(body)
    if (command === 'Z') { out.push({ type: 'Z' }); x = startX; y = startY; last = 'Z'; continue }
    // Drawing on after a close starts a new outline there; a slide needs that move written out.
    if (last === 'Z' && command !== 'M' && list.length >= size) out.push({ type: 'M', x, y })
    for (let i = 0; i + size <= list.length; i += size) {
      const p = list.slice(i, i + size)
      const [ox, oy] = relative ? [x, y] : [0, 0]
      const n = (index: number) => p[index]! + (index % 2 ? oy : ox)
      const curve = (x1: number, y1: number, x2: number, y2: number, ex: number, ey: number) => { out.push({ type: 'C', x1, y1, x2, y2, x: ex, y: ey }); x = ex; y = ey }
      const quad = (qx: number, qy: number, ex: number, ey: number) => {
        curve(x + (qx - x) * 2 / 3, y + (qy - y) * 2 / 3, ex + (qx - ex) * 2 / 3, ey + (qy - ey) * 2 / 3, ex, ey)
        handleX = qx; handleY = qy
      }
      if (command === 'M') { x = n(0); y = n(1); startX = x; startY = y; out.push({ type: 'M', x, y }) }
      else if (command === 'L') { x = n(0); y = n(1); out.push({ type: 'L', x, y }) }
      else if (command === 'H') { x = p[0]! + ox; out.push({ type: 'L', x, y }) }
      else if (command === 'V') { y = p[0]! + oy; out.push({ type: 'L', x, y }) }
      else if (command === 'C') { const [x2, y2] = [n(2), n(3)]; curve(n(0), n(1), x2, y2, n(4), n(5)); handleX = x2; handleY = y2 }
      else if (command === 'S') {
        const [x1, y1] = 'CS'.includes(last || '-') ? [2 * x - handleX, 2 * y - handleY] : [x, y]
        const [x2, y2] = [n(0), n(1)]
        curve(x1, y1, x2, y2, n(2), n(3)); handleX = x2; handleY = y2
      } else if (command === 'Q') quad(n(0), n(1), n(2), n(3))
      else if (command === 'T') { const [qx, qy] = 'QT'.includes(last || '-') ? [2 * x - handleX, 2 * y - handleY] : [x, y]; quad(qx, qy, n(0), n(1)) }
      else if (command === 'A') {
        const [ex, ey] = [p[5]! + ox, p[6]! + oy]
        out.push(...arc(x, y, p[0]!, p[1]!, p[2]!, p[3] === 1, p[4] === 1, ex, ey)); x = ex; y = ey
      }
      last = command
      if (command === 'M') command = 'L'
    }
  }
  return out
}

export const transformPath = (path: readonly Segment[], m: Matrix): Segment[] => path.map(segment => {
  if (segment.type === 'Z') return segment
  const [x, y] = at(m, segment.x, segment.y)
  if (segment.type !== 'C') return { type: segment.type, x, y }
  const [x1, y1] = at(m, segment.x1, segment.y1)
  const [x2, y2] = at(m, segment.x2, segment.y2)
  return { type: 'C', x1, y1, x2, y2, x, y }
})

/** The separate outlines of a path, each starting with its move. */
export function subpaths(path: readonly Segment[]): Segment[][] {
  const out: Segment[][] = []
  for (const segment of path) {
    if (segment.type === 'M' || !out.length) out.push([])
    out.at(-1)!.push(segment)
  }
  return out.filter(part => part.length > 1)
}

/** A path as points along it, close enough to measure with. */
export function flatten(path: readonly Segment[]): Array<[number, number]> {
  const out: Array<[number, number]> = []
  let [x, y] = [0, 0]
  for (const s of path) {
    if (s.type === 'Z') continue
    if (s.type === 'C') {
      for (let i = 1; i < 12; i++) {
        const [t, u] = [i / 12, 1 - i / 12]
        out.push([u * u * u * x + 3 * u * u * t * s.x1 + 3 * u * t * t * s.x2 + t * t * t * s.x, u * u * u * y + 3 * u * u * t * s.y1 + 3 * u * t * t * s.y2 + t * t * t * s.y])
      }
    }
    out.push([s.x, s.y]); x = s.x; y = s.y
  }
  return out
}

export function boundsOf(points: ReadonlyArray<readonly [number, number]>): Box | null {
  if (!points.length) return null
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity]
  for (const [x, y] of points) { left = Math.min(left, x); top = Math.min(top, y); right = Math.max(right, x); bottom = Math.max(bottom, y) }
  return { x: left, y: top, width: right - left, height: bottom - top }
}
export const corners = (box: Box, m: Matrix) => [at(m, box.x, box.y), at(m, box.x + box.width, box.y), at(m, box.x + box.width, box.y + box.height), at(m, box.x, box.y + box.height)]
export const union = (boxes: ReadonlyArray<Box | null>): Box | null => boundsOf(boxes.flatMap(box => (box ? corners(box, IDENTITY) : [])))
export const grow = (box: Box, by: number): Box => ({ x: box.x - by, y: box.y - by, width: box.width + 2 * by, height: box.height + 2 * by })
export function intersect(a: Box, b: Box): Box | null {
  const [x, y] = [Math.max(a.x, b.x), Math.max(a.y, b.y)]
  const [width, height] = [Math.min(a.x + a.width, b.x + b.width) - x, Math.min(a.y + a.height, b.y + b.height) - y]
  return width > 0 && height > 0 ? { x, y, width, height } : null
}
export const contains = (outer: Box, inner: Box, slack = 0.5) => inner.x >= outer.x - slack && inner.y >= outer.y - slack &&
  inner.x + inner.width <= outer.x + outer.width + slack && inner.y + inner.height <= outer.y + outer.height + slack

function winding(polygon: ReadonlyArray<readonly [number, number]>, px: number, py: number): number {
  let turns = 0
  for (let i = 0; i < polygon.length; i++) {
    const [x0, y0] = polygon[i]!
    const [x1, y1] = polygon[(i + 1) % polygon.length]!
    const side = (x1 - x0) * (py - y0) - (px - x0) * (y1 - y0)
    if (y0 <= py) { if (y1 > py && side > 0) turns++ } else if (y1 <= py && side < 0) turns--
  }
  return turns
}
const area = (polygon: ReadonlyArray<readonly [number, number]>) => polygon.reduce((sum, [x, y], i) => { const [nx, ny] = polygon[(i + 1) % polygon.length]!; return sum + x * ny - nx * y }, 0) / 2

/**
 * A path filled by SVG's nonzero rule as parts Office can fill. Office fills one path by the even-odd rule, which
 * would punch a hole wherever two outlines of a glyph or symbol overlap, so each outline goes in a part with only
 * the holes that are its own.
 */
export function solidParts(path: readonly Segment[]): Segment[][] {
  const outlines = subpaths(path)
  if (outlines.length < 2) return [outlines.flat()]
  const shapes = outlines.map(outline => { const polygon = flatten(outline); return { outline, polygon, area: area(polygon), box: boundsOf(polygon)! } })
  const holder = shapes.map((shape, index) => {
    const [px, py] = shape.polygon[0]!
    let around = 0
    let nearest = -1
    shapes.forEach((other, otherIndex) => {
      if (otherIndex === index || Math.abs(other.area) <= Math.abs(shape.area) || !contains(other.box, { x: px, y: py, width: 0, height: 0 })) return
      const turns = winding(other.polygon, px, py)
      if (!turns) return
      around += turns
      if (nearest < 0 || Math.abs(other.area) < Math.abs(shapes[nearest]!.area)) nearest = otherIndex
    })
    return around && around + Math.sign(shape.area) === 0 ? nearest : -1
  })
  return shapes.flatMap((shape, index) => (holder[index]! >= 0 ? [] : [[...shape.outline, ...shapes.flatMap((hole, holeIndex) => (holder[holeIndex] === index ? hole.outline : []))]]))
}
