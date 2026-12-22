/** A small SVG tree, read and written without a DOM. */
import { XMLParser } from 'fast-xml-parser'

export interface SvgNode { tag: string; attrs: Record<string, string>; children: Array<SvgNode | string> }

const parser = new XMLParser({ preserveOrder: true, ignoreAttributes: false, attributeNamePrefix: '', processEntities: false, trimValues: false, parseTagValue: false, parseAttributeValue: false, ignoreDeclaration: true, ignorePiTags: true })
const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }
export const decode = (text: string) => text.replace(/&(#x[\da-f]+|#\d+|\w+);/gi, (whole, name: string) => (
  name[0] === '#' ? String.fromCodePoint(/^#x/i.test(name) ? parseInt(name.slice(2), 16) : Number(name.slice(1))) : ENTITIES[name] ?? whole))

type Raw = Record<string, unknown>
function convert(raw: Raw): SvgNode | string {
  const tag = Object.keys(raw).find(key => key !== ':@')!
  if (tag === '#text') return String(raw[tag])
  return { tag, attrs: { ...(raw[':@'] as Record<string, string> | undefined) }, children: (raw[tag] as Raw[]).map(convert) }
}

/** The root `<svg>` of a drawing. */
export function parseSvg(text: string): SvgNode {
  if (/<!DOCTYPE|<!ENTITY/i.test(text)) throw new Error('document-kit: a slide drawing may not carry a document type')
  const root = (parser.parse(text) as Raw[]).map(convert).find((node): node is SvgNode => typeof node !== 'string' && node.tag === 'svg')
  if (!root) throw new Error('document-kit: a slide drawing is not an SVG document')
  return root
}

export const elements = (node: SvgNode) => node.children.filter((child): child is SvgNode => typeof child !== 'string')
export function* descendants(node: SvgNode): Generator<SvgNode> {
  for (const child of elements(node)) { yield child; yield* descendants(child) }
}

/** The node as text. Attribute values and text stay as they were written, so nothing is escaped twice. */
export function serialize(node: SvgNode, skip: (node: SvgNode) => boolean = () => false): string {
  if (skip(node)) return ''
  const attrs = Object.entries(node.attrs).map(([key, value]) => ` ${key}="${value.replace(/"/g, '&quot;')}"`).join('')
  const inner = node.children.map(child => (typeof child === 'string' ? child : serialize(child, skip))).join('')
  return inner ? `<${node.tag}${attrs}>${inner}</${node.tag}>` : `<${node.tag}${attrs}/>`
}
