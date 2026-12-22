/**
 * A document on dark paper: the same content with its colours turned over. The page takes a dark colour, ink becomes
 * light, and every colour the document and its theme name is flipped by its lightness with its hue kept, so a brand's
 * green heading stays green, a pale table band becomes a band a little lighter than the page, and hairlines stay
 * hairlines. The Word file, the PDF and the HTML page all follow, since only the document changes.
 */
import { resolveTheme } from './theme'
import type { Document, ImageData, ThemeInput } from './types'

export interface DarkOptions {
  /** The page's colour, a hex colour; `0c0e11` by default. */
  background?: string
  /** What black ink becomes, a hex colour; `f1f3f5` by default. */
  ink?: string
  /**
   * A picture for the dark page in place of the document's own (a logo drawn for dark backgrounds, a chart drawn
   * again). Pictures are otherwise left as they are: one with a clear background and dark ink cannot be read here.
   */
  picture?: (image: ImageData) => ImageData
}

type Rgb = readonly [number, number, number]

const parse = (hex: string): Rgb | null => {
  const found = /^#?([0-9a-f]{6}|[0-9a-f]{3})$/i.exec(hex.trim())
  if (!found) return null
  const full = found[1]!.length === 3 ? found[1]!.replace(/./g, '$&$&') : found[1]!
  return [0, 2, 4].map((at) => parseInt(full.slice(at, at + 2), 16) / 255) as unknown as Rgb
}
const linear = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)
const gamma = (v: number) => (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055)

/** Björn Ottosson's Oklab, in which equal steps of lightness look equal: https://bottosson.github.io/posts/oklab/ */
function toLab(rgb: Rgb): Rgb {
  const [r, g, b] = rgb.map(linear) as unknown as Rgb
  const l = Math.cbrt(0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b)
  const m = Math.cbrt(0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b)
  const s = Math.cbrt(0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b)
  return [
    0.2104542553 * l + 0.793617785 * m - 0.0040720468 * s,
    1.9779984951 * l - 2.428592205 * m + 0.4505937099 * s,
    0.0259040371 * l + 0.7827717662 * m - 0.808675766 * s,
  ]
}
function fromLab([L, a, b]: Rgb): Rgb {
  const l = (L + 0.3963377774 * a + 0.2158037573 * b) ** 3
  const m = (L - 0.1055613458 * a - 0.0638541728 * b) ** 3
  const s = (L - 0.0894841775 * a - 1.291485548 * b) ** 3
  return [
    gamma(4.0767416621 * l - 3.3077115913 * m + 0.2309699292 * s),
    gamma(-1.2684380046 * l + 2.6097574011 * m - 0.3413193965 * s),
    gamma(-0.0041960863 * l - 0.7034186147 * m + 1.707614701 * s),
  ]
}
const luminance = (rgb: Rgb) => {
  const [r, g, b] = rgb.map(linear) as unknown as Rgb
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}
const contrast = (a: Rgb, b: Rgb) => {
  const [x, y] = [luminance(a), luminance(b)]
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)
}
const WHITE: Rgb = [1, 1, 1]

/** The colour nearest this lightness and hue that a screen can show: less colourful until it fits. */
function shown(L: number, a: number, b: number): Rgb {
  for (let share = 1; share > 0; share -= 0.05) {
    const rgb = fromLab([L, a * share, b * share])
    if (rgb.every((v) => v >= -0.002 && v <= 1.002)) return rgb.map((v) => Math.min(1, Math.max(0, v))) as unknown as Rgb
  }
  return fromLab([L, 0, 0]).map((v) => Math.min(1, Math.max(0, v))) as unknown as Rgb
}
const hexOf = (rgb: Rgb) =>
  rgb.map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('')

/**
 * How a hex colour on white paper is written on the dark page. Text keeps the contrast it had on white, as far as the
 * ink goes and never under 5:1 where it could be read: a flip of lightness alone leaves near-black ink a dull grey.
 */
export function darkColor(options: DarkOptions = {}): (hex: string, use?: 'text' | 'fill') => string {
  const paper = parse(options.background ?? '0c0e11')
  const ink = parse(options.ink ?? 'f1f3f5')
  if (!paper || !ink) throw new Error('document-kit: a dark page takes hex colours for its background and ink')
  const [from, to] = [toLab(ink)[0], toLab(paper)[0]]
  /** What text must reach on the dark page; nothing for text too faint to read on white, which stays faint. */
  const wanted = (given: Rgb) => {
    const had = contrast(given, WHITE)
    return had < 3 ? 0 : Math.min(contrast(ink, paper), Math.max(5, had))
  }
  return (hex, use = 'fill') => {
    const given = parse(hex)
    if (!given) return hex
    const [L, a, b] = toLab(given)
    // Greys lean to the page's own tint, so a neutral band does not look dirty beside it.
    if (Math.hypot(a, b) < 0.004) {
      const at = (share: number) => {
        const [i, p] = [toLab(ink), toLab(paper)]
        return shown(i[0] + (p[0] - i[0]) * share, i[1] + (p[1] - i[1]) * share, i[2] + (p[2] - i[2]) * share)
      }
      let share = L
      while (use === 'text' && contrast(at(share), paper) < wanted(given) && share > 0) share -= 0.02
      return hexOf(at(Math.max(0, share)))
    }
    let lightness = from + (to - from) * L
    let out = shown(lightness, a, b)
    while (use === 'text' && contrast(out, paper) < wanted(given) && lightness < 1) {
      lightness += 0.02
      out = shown(Math.min(1, lightness), a, b)
    }
    return hexOf(out)
  }
}

const FILL = /^(shading|\w+Fill)$/
/** Word's deep highlight colours, on which light text reads. */
const DEEP = /^(dark|black$|blue$)/
/** A border's own colour is a line, whatever holds it. */
const isBorder = (value: object) => 'style' in value && ('width' in value || 'space' in value) && !('type' in value)

/** The document on dark paper. Expand custom blocks first (`expandDocument`): what they draw is not in it before. */
export function darkDocument(document: Document, options: DarkOptions = {}): Document {
  const turn = darkColor(options)
  const seen = new Map<object, unknown>()
  const walk = (value: unknown): unknown => {
    if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value) || value instanceof ArrayBuffer) return value
    if (value instanceof Date) return value
    const known = seen.get(value)
    if (known) return known
    if (Array.isArray(value)) {
      const out: unknown[] = []
      seen.set(value, out)
      for (const item of value) out.push(walk(item))
      return out
    }
    const picture = 'bytes' in value && ArrayBuffer.isView(value.bytes)
    if (picture) return options.picture ? options.picture(value as ImageData) : value
    const line = isBorder(value)
    const out: Record<string, unknown> = {}
    seen.set(value, out)
    for (const [key, item] of Object.entries(value)) {
      // A workbook is a file, not a picture, and keeps its own colours.
      if (key === 'workbook') out[key] = item
      else if (typeof item !== 'string') out[key] = walk(item)
      else if (key === 'color') out[key] = item && turn(item, line ? 'fill' : 'text')
      else if (FILL.test(key)) out[key] = item && turn(item)
      else out[key] = item
    }
    // Word's highlights keep their bright colours, so the text on one stays dark.
    if (typeof out.highlight === 'string' && !DEEP.test(out.highlight)) out.color = '111111'
    return out
  }
  const { page, ...look } = resolveTheme(document.theme)
  return {
    ...document,
    theme: { ...(walk(look) as ThemeInput), page: { ...page, background: options.background ?? '0c0e11' } },
    ...(document.styles ? { styles: walk(document.styles) as NonNullable<Document['styles']> } : {}),
    ...(document.textRules ? { textRules: walk(document.textRules) as NonNullable<Document['textRules']> } : {}),
    sections: walk(document.sections) as Document['sections'],
  }
}
