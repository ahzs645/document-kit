import PptxGenJS from 'pptxgenjs'
import type { Document, FigureBlock, ListItem, RichText } from '../model/types'
import { isRichText, plainText } from '../model/inline'
import { resolveImage } from '../model/image'
import { figureCaption, guideBlocks, guideImageUrl, guideRows } from './blocks'

export interface WriteSlidesOptions {
  /** Name stored as the deck's creator when the document does not specify an author. */
  creator?: string
  /** Label on the first slide. */
  introLabel?: string
}

function slideLines(text: string): string[] {
  return text.split('\n').flatMap(paragraph => {
    const lines: string[] = []
    let line = ''
    for (const word of paragraph.split(/\s+/).filter(Boolean)) {
      if (line && [...`${line} ${word}`].length > 62) { lines.push(line); line = '' }
      for (const char of (line ? ' ' : '') + word) {
        if ([...line].length === 62) { lines.push(line); line = '' }
        line += char
      }
    }
    return [...lines, line]
  })
}

function listText(items: readonly (ListItem | RichText)[]): string {
  return items.map(value => {
    const item = isRichText(value) ? { content: value } : value
    return `• ${plainText(item.content)}${item.items?.length ? `\n${listText(item.items)}` : ''}`
  }).join('\n')
}

/** Write editable 16:9 slides, with continuation slides for long text and distinct figure slides. */
export async function writeSlides(source: Document, options: WriteSlidesOptions = {}): Promise<Uint8Array> {
  const deck = new PptxGenJS()
  deck.layout = 'LAYOUT_WIDE'
  deck.title = source.metadata?.title ?? ''
  deck.subject = source.metadata?.description ?? source.metadata?.subject ?? ''
  deck.author = source.metadata?.author ?? options.creator ?? 'document-kit'
  deck.theme = { headFontFace: 'Arial', bodyFontFace: 'Arial' }
  const accent = (source.theme?.link?.color ?? '2563EB').replace(/^#/, '')
  const newSlide = () => {
    const slide = deck.addSlide()
    slide.background = { color: 'F3F6FA' }
    return slide
  }
  const addText = (title: string, body: string, label: string) => {
    const lines = slideLines(body)
    for (let offset = 0; offset < lines.length; offset += 10) {
      const slide = newSlide()
      slide.addText(label, { x: 0.7, y: 0.35, w: 12, h: 0.4, color: accent, fontSize: 13, margin: 0 })
      slide.addText(title + (offset ? ' (continued)' : ''), {
        x: 0.7, y: 0.95, w: 12, h: 1.3, fontSize: 28, bold: true, color: '172238', margin: 0, fit: 'shrink',
      })
      slide.addText(lines.slice(offset, offset + 10).join('\n'), {
        x: 0.7, y: 2.5, w: 12, h: 4.35, fontSize: 22, color: '172238', margin: 0, valign: 'top', fit: 'shrink',
      })
      slide.addNotes(`${title}\n\n${body}`)
    }
  }
  const addFigure = (title: string, body: string, figure: FigureBlock) => {
    if (!figure.image) { addText(title, plainText(figure.placeholder), 'Figure'); return }
    const slide = newSlide()
    slide.addText(title, { x: 0.6, y: 0.25, w: 12.1, h: 0.7, fontSize: 24, bold: true, color: '172238', fit: 'shrink' })
    const caption = [figureCaption(figure), plainText(figure.note)].filter(Boolean).join('\n')
    const { width, height } = resolveImage(figure.image)
    const scale = Math.min(12.1 / width, (caption ? 5.05 : 5.8) / height)
    slide.addImage({ data: guideImageUrl(figure.image), x: (13.333 - width * scale) / 2, y: 1.2,
      w: width * scale, h: height * scale, ...(figure.alt ? { altText: figure.alt } : {}) })
    if (caption) slide.addText(caption, { x: 0.6, y: 6.35, w: 12.1, h: 0.7, fontSize: 12, color: '516077', fit: 'shrink' })
    slide.addNotes([body, caption].filter(Boolean).join('\n\n'))
  }

  let title = ''
  let label = options.introLabel ?? ''
  let chapter = ''
  let paragraphs: string[] = []
  let figures: FigureBlock[] = []
  let tableShown = false
  const flush = () => {
    if (!paragraphs.length && !figures.length && (tableShown || !title)) return
    const body = paragraphs.join('\n\n')
    addText(title || deck.title, body, label)
    for (const figure of figures) addFigure(title || deck.title, body, figure)
    paragraphs = []
    figures = []
  }
  for (const block of guideBlocks(source)) {
    if (block.type === 'heading') {
      flush()
      tableShown = false
      title = plainText(block.content)
      if (block.level === 2) { chapter = title; label = 'Chapter' }
      else if (block.level > 2) label = chapter
    } else if (block.type === 'table') {
      if (paragraphs.length || figures.length) flush()
      tableShown = true
      const rows = guideRows(block)
      const caption = plainText(block.caption?.text)
      const slide = newSlide()
      slide.addText(caption || title || deck.title, {
        x: 0.6, y: 0.25, w: 12.1, h: 0.7, fontSize: 23, bold: true, color: '172238', fit: 'shrink',
      })
      const header = block.rows[0]?.role === 'header'
      slide.addTable(rows.map((cells, i) => cells.map(text => ({
        text, options: header && !i ? { fill: { color: accent }, color: 'FFFFFF', bold: true } : {},
      }))), {
        x: 0.6, y: 1.1, w: 12.1, fontSize: 15, color: '172238', margin: 0.1,
        border: { type: 'solid', color: 'D5DFE8', pt: 0.6 }, autoPage: true, autoPageRepeatHeader: header,
        autoPageSlideStartY: 0.6, autoPageHeaderRows: header ? 1 : 0,
      })
      if (block.note) paragraphs.push(plainText(block.note))
    } else if (block.type === 'paragraph') {
      if (block.disclosure) paragraphs.push(block.disclosure)
      paragraphs.push(plainText(block.content))
    }
    else if (block.type === 'figure') figures.push(block)
    else if (block.type === 'list') paragraphs.push(listText(block.items))
  }
  flush()
  const bytes = await deck.write({ outputType: 'arraybuffer', compression: true })
  return new Uint8Array(bytes as ArrayBuffer)
}
