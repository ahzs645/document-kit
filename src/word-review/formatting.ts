import { poAttr, poChildren, poFirstChild, poTag, poToggle, type PoNode } from '../ream/core/po-helpers'
import { dateOf } from './dates'
import { serializeXmlTree } from './package'
import type { FormatRevision, ReviewFormat } from './types'

export const PLAIN: ReviewFormat = { bold: false, italic: false }

/** Bold, italics and position a character style brings along. */
export type CharacterStyles = ReadonlyMap<string, Partial<ReviewFormat>>

const direct = (properties: PoNode | undefined): Partial<ReviewFormat> => {
  if (properties === undefined) return {}
  const bold = poToggle(poFirstChild(properties, 'w:b'))
  const italic = poToggle(poFirstChild(properties, 'w:i'))
  const alignment = poAttr(poFirstChild(properties, 'w:vertAlign'), 'val')
  return {
    ...(bold === undefined ? {} : { bold }),
    ...(italic === undefined ? {} : { italic }),
    ...(alignment === 'superscript' || alignment === 'subscript' ? { script: alignment } : {}),
  }
}

export const readFormat = (properties: PoNode | undefined, styles: CharacterStyles): ReviewFormat => ({
  ...PLAIN,
  ...styles.get(poAttr(poFirstChild(properties, 'w:rStyle'), 'val') ?? ''),
  ...direct(properties),
})

export const readCharacterStyles = (root: PoNode | undefined): CharacterStyles => {
  const own = new Map<string, { basedOn?: string; format: Partial<ReviewFormat> }>()
  for (const style of poChildren(root)) {
    if (poTag(style) !== 'w:style' || poAttr(style, 'type') !== 'character') continue
    const id = poAttr(style, 'styleId')
    if (id === undefined) continue
    const basedOn = poAttr(poFirstChild(style, 'w:basedOn'), 'val')
    own.set(id, { ...(basedOn === undefined ? {} : { basedOn }), format: direct(poFirstChild(style, 'w:rPr')) })
  }
  const resolve = (id: string, seen: ReadonlySet<string>): Partial<ReviewFormat> => {
    const style = own.get(id)
    if (style === undefined || seen.has(id)) return {}
    return { ...(style.basedOn === undefined ? {} : resolve(style.basedOn, new Set([...seen, id]))), ...style.format }
  }
  return new Map([...own.keys()].map((id) => [id, resolve(id, new Set())]))
}

const PROPERTY_NAMES: Readonly<Record<string, string>> = {
  'w:b': 'bold',
  'w:i': 'italics',
  'w:u': 'underline',
  'w:strike': 'strikethrough',
  'w:dstrike': 'strikethrough',
  'w:vertAlign': 'raised or lowered',
  'w:rFonts': 'font',
  'w:sz': 'size',
  'w:color': 'colour',
  'w:highlight': 'highlighting',
  'w:shd': 'highlighting',
  'w:rStyle': 'style',
  'w:caps': 'capitals',
  'w:smallCaps': 'small capitals',
  'w:spacing': 'letter spacing',
  'w:position': 'raised or lowered',
}

// Twins for other scripts, proofing language and typing sessions: a reader
// would not see any difference.
const INVISIBLE = new Set(['w:bCs', 'w:iCs', 'w:szCs', 'w:lang', 'w:noProof', 'w:kern', 'w:webHidden', 'w:rPrChange'])

const isRevision = (tag: string): boolean => tag === 'w:ins' || tag === 'w:del' || tag === 'w:moveFrom' || tag === 'w:moveTo'

const visibleProperties = (properties: PoNode | undefined): Map<string, string> =>
  new Map(
    poChildren(properties).flatMap((child): [string, string][] => {
      const tag = poTag(child)
      return tag === undefined || INVISIBLE.has(tag) || isRevision(tag) ? [] : [[tag, serializeXmlTree([child])]]
    }),
  )

export const readFormatRevision = (properties: PoNode | undefined, styles: CharacterStyles): FormatRevision | undefined => {
  const change = poFirstChild(properties, 'w:rPrChange')
  if (change === undefined) return undefined
  const previous = poFirstChild(change, 'w:rPr')
  const now = visibleProperties(properties)
  const then = visibleProperties(previous)
  const changed = [...new Set([...now.keys(), ...then.keys()])]
    .filter((tag) => now.get(tag) !== then.get(tag))
    .map((tag) => PROPERTY_NAMES[tag] ?? 'other formatting')
  if (changed.length === 0) return undefined
  const author = poAttr(change, 'author')
  const date = dateOf(change)
  return {
    id: poAttr(change, 'id') ?? '',
    ...(author === undefined ? {} : { author }),
    ...(date === undefined ? {} : { date }),
    before: readFormat(previous, styles),
    changed: [...new Set(changed)],
  }
}

export const isSameFormat = (first: ReviewFormat, second: ReviewFormat): boolean =>
  first.bold === second.bold && first.italic === second.italic && first.script === second.script
