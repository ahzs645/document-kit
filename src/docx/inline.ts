/** Inline text to docx runs: styles, links, fields, breaks, tabs, blanks and pictures in a line. */
import {
  CheckBox,
  ExternalHyperlink,
  InternalHyperlink,
  ImageRun,
  NoBreakHyphen,
  PageNumber,
  Tab,
  TextRun,
  type IRunOptions,
  type ParagraphChild,
} from 'docx'
import { characterStyleId, inlineSize, resolveImage, resolveSentences } from '../model/index'
import type { InlineImage, PictureCrop, RichText, TextStyle } from '../model/types'
import type { WriterContext } from './context'
import { fontSize, hex, kernHalfPoints, pixels, twips } from './units'

/**
 * A model text style as docx run options. Only what is set is written, so styles underneath show through. `reset`
 * writes a size's character scale even at 100% ({@link fontSize}), for a document whose styles scale theirs.
 */
export function runOptions(style: TextStyle, reset = false): IRunOptions {
  const out: Record<string, unknown> = {}
  if (style.bold !== undefined) out.bold = style.bold
  if (style.italic !== undefined) out.italics = style.italic
  if (style.underline) out.underline = {}
  if (style.strike !== undefined) out.strike = style.strike
  if (style.superscript) out.superScript = true
  if (style.subscript) out.subScript = true
  if (style.smallCaps !== undefined) out.smallCaps = style.smallCaps
  if (style.allCaps !== undefined) out.allCaps = style.allCaps
  if (style.color) out.color = hex(style.color)
  if (style.size !== undefined) Object.assign(out, fontSize(style.size, reset))
  if (style.font) out.font = style.font
  if (style.highlight) out.highlight = style.highlight
  // The docx library leaves out a spacing of 0; a value under one twip writes the explicit 0 a style's tracking needs
  // to be undone.
  if (style.characterSpacing !== undefined) out.characterSpacing = twips(style.characterSpacing) || Number.EPSILON
  if (style.kern !== undefined) out.kern = kernHalfPoints(style.kern)
  if (style.characterStyle) out.style = style.characterStyle
  return out as IRunOptions
}

/** The style keys of a run, without its content keys. */
function styleOf(value: TextStyle & Record<string, unknown>): TextStyle {
  const out: TextStyle = {}
  const keys: Array<keyof TextStyle> = [
    'bold',
    'italic',
    'underline',
    'strike',
    'superscript',
    'subscript',
    'smallCaps',
    'allCaps',
    'color',
    'size',
    'font',
    'highlight',
    'characterSpacing',
    'kern',
    'characterStyle',
  ]
  for (const key of keys) {
    if (value[key] !== undefined) (out as Record<string, unknown>)[key] = value[key]
  }
  return out
}

export interface InlineBase {
  style?: TextStyle
  /** The source of the container (a cell, a field row, a block), for runs that do not name their own. */
  source?: string
}

/** A blank rule: underlined no-break spaces, about `width` points long at the text size. */
function blankRun(width: number, size: number, style: TextStyle, reset = false): TextRun {
  const count = Math.max(4, Math.round(width / (size * 0.25)))
  return new TextRun({ ...runOptions(style, reset), underline: {}, text: ' '.repeat(count) })
}

/** Plain text with its newlines as line breaks, its tab characters as tabs and its no-break hyphens as Word's. */
function textRuns(text: string, options: IRunOptions): TextRun[] {
  const out: TextRun[] = []
  text.split('\n').forEach((line, index) => {
    if (index) out.push(new TextRun({ ...options, break: 1 }))
    const parts = line.split('\t')
    parts.forEach((part, partIndex) => {
      if (partIndex) out.push(new TextRun({ ...options, children: [new Tab()] }))
      if (!part) return
      // U+2011 is written as Word's own no-break hyphen, which every font draws as its hyphen.
      if (!part.includes('\u2011')) {
        out.push(new TextRun({ ...options, text: part }))
        return
      }
      const children: Array<string | NoBreakHyphen> = []
      part.split('\u2011').forEach((piece, at) => {
        if (at) children.push(new NoBreakHyphen())
        if (piece) children.push(piece)
      })
      out.push(new TextRun({ ...options, children }))
    })
  })
  return out
}

/** What a picture run may carry beyond its size: a crop (shares cut away at each edge) and a solid frame. */
export interface PictureLook {
  crop?: PictureCrop
  /** A frame of this width (points) and colour (hex). */
  border?: { width: number; color: string }
}

/**
 * The media an `ImageRun` writes: the raster, or the SVG with the raster as its fallback (Office's `asvg:svgBlip`
 * extension).
 */
export function imageMedia(image: InlineImage['image'], info: { format: 'png' | 'jpeg' }) {
  const raster = { type: info.format === 'jpeg' ? ('jpg' as const) : ('png' as const), data: image.bytes }
  return image.svg ? { type: 'svg' as const, data: new TextEncoder().encode(image.svg), fallback: raster } : raster
}

export function imageRun(
  image: InlineImage['image'],
  width: number,
  height: number,
  alt?: string,
  look: PictureLook = {},
): ImageRun {
  const info = resolveImage(image)
  const crop = look.crop
  return new ImageRun({
    ...imageMedia(image, info),
    transformation: { width: pixels(width), height: pixels(height) },
    ...(alt ? { altText: { name: alt, description: alt, title: alt } } : {}),
    // The docx library takes the crop in percent of each side and writes `a:srcRect` in thousandths of one.
    ...(crop && Object.values(crop).some((share) => (share ?? 0) > 0)
      ? {
          crop: {
            top: (crop.top ?? 0) * 100,
            right: (crop.right ?? 0) * 100,
            bottom: (crop.bottom ?? 0) * 100,
            left: (crop.left ?? 0) * 100,
          },
        }
      : {}),
    ...(look.border
      ? {
          outline: {
            type: 'solidFill' as const,
            solidFillType: 'rgb' as const,
            value: hex(look.border.color),
            width: Math.round(look.border.width * EMU_PER_POINT),
          },
        }
      : {}),
  })
}

const EMU_PER_POINT = 12700

/**
 * A crop checked and the pixels it leaves: each share in [0, 1), and less than the whole picture cut away across and
 * down. Throws, naming the crop, on anything else.
 */
export function croppedPixels(info: { width: number; height: number }, crop: PictureCrop | undefined) {
  if (!crop) return { width: info.width, height: info.height }
  const { top = 0, right = 0, bottom = 0, left = 0 } = crop
  const ok = [top, right, bottom, left].every((share) => Number.isFinite(share) && share >= 0 && share < 1)
  if (!ok || left + right >= 1 || top + bottom >= 1) {
    throw new Error(`document-kit: crop ${JSON.stringify(crop)} must cut away shares from 0 to 1 that leave part of the picture`)
  }
  return { width: info.width * (1 - left - right), height: info.height * (1 - top - bottom) }
}

/**
 * Rich text as docx paragraph children. Sentences with a missing slot are left out ({@link resolveSentences}). Runs
 * that carry a source (their own, else the container's) take the writer's style for that source over their own.
 */
export function inlineChildren(text: RichText, context: WriterContext, base: InlineBase = {}): ParagraphChild[] {
  const children: ParagraphChild[] = []
  const baseStyle = base.style ?? {}
  const reset = context.scaledSizes ?? false
  const sourced = (style: TextStyle, source: string | undefined): TextStyle => {
    const from = source ?? base.source
    const mark = from ? context.sourceStyles[from] : undefined
    const out = mark ? { ...style, ...mark } : style
    characterStyleId(context.styles, out.characterStyle)
    return out
  }
  for (const inline of resolveSentences(text)) {
    if (typeof inline === 'string') {
      children.push(...textRuns(inline, runOptions(sourced(baseStyle, undefined), reset)))
      continue
    }
    switch (inline.type) {
      case 'text': {
        const style = sourced({ ...baseStyle, ...styleOf(inline as unknown as TextStyle & Record<string, unknown>) }, inline.source)
        if (inline.link) {
          const linkStyle: TextStyle = {
            color: context.theme.link.color,
            ...(context.theme.link.underline ? { underline: true } : {}),
            ...style,
          }
          const runs = textRuns(inline.text, runOptions(linkStyle, reset))
          children.push(inline.link.startsWith('#')
            ? new InternalHyperlink({ anchor: inline.link.slice(1), children: runs })
            : new ExternalHyperlink({ link: inline.link, children: runs }))
        } else {
          children.push(...textRuns(inline.text, runOptions(style, reset)))
        }
        break
      }
      case 'footnote':
        if (context.part !== 'body') throw new Error('document-kit: footnote citations belong in the document body')
        children.push(context.footnotes.reference(inline.id))
        break
      case 'field': {
        const style = sourced({ ...baseStyle, ...styleOf(inline as unknown as TextStyle & Record<string, unknown>) }, undefined)
        const field =
          inline.field === 'page'
            ? PageNumber.CURRENT
            : inline.field === 'pages'
              ? PageNumber.TOTAL_PAGES
              : PageNumber.TOTAL_PAGES_IN_SECTION
        children.push(new TextRun({ ...runOptions(style, reset), children: [field] }))
        break
      }
      case 'break':
        children.push(new TextRun({ ...runOptions(baseStyle, reset), break: 1 }))
        break
      case 'tab':
        children.push(new TextRun({ ...runOptions(baseStyle, reset), children: [new Tab()] }))
        break
      case 'blank': {
        const style = sourced({ ...baseStyle, ...styleOf(inline as unknown as TextStyle & Record<string, unknown>) }, inline.source)
        if (inline.show === 'placeholder') {
          // The bracketed name, marked so it cannot pass for prose.
          children.push(...textRuns(`[${inline.what ?? ''}]`, runOptions({ ...style, ...context.theme.placeholderMark }, reset)))
          break
        }
        const size = style.size ?? context.theme.body.size
        children.push(blankRun(inline.width ?? context.theme.blankWidth, size, style, reset))
        break
      }
      case 'checkbox':
        // A real check box (a content control Word lets the reader tick), its box drawn from the symbol character.
        children.push(new CheckBox({ checked: inline.checked }))
        break
      case 'image': {
        const size = inlineSize(inline)
        children.push(imageRun(inline.image, size.width, size.height, inline.alt))
        break
      }
      case 'sentence':
        // resolveSentences turned every printed sentence into a text run.
        break
    }
  }
  return children
}

/** A blank rule on its own, for a null field value or signature line. */
export function blankChildren(context: WriterContext, style: TextStyle, width?: number): ParagraphChild[] {
  return [blankRun(width ?? context.theme.blankWidth, style.size ?? context.theme.body.size, style)]
}
