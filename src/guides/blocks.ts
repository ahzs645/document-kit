import { base64 } from '../html/css'
import { resolveImage } from '../model/image'
import { isRichText, plainText } from '../model/inline'
import { expandDocument } from '../model/custom'
import type { Block, Document, FigureBlock, ImageData, TableBlock } from '../model/types'

type GuideBlock = Extract<Block, { type: 'heading' | 'paragraph' | 'figure' | 'list' | 'table' | 'toc' | 'pageBreak' | 'spacer' }>

/** Guide writers share the same body order and reject blocks they cannot represent. */
export function guideBlocks(source: Document): GuideBlock[] {
  return expandDocument(source).sections.flatMap(section => section.body.map(block => {
    switch (block.type) {
      case 'heading': case 'paragraph': case 'figure': case 'list': case 'table': case 'toc': case 'pageBreak': case 'spacer': return block
      default: throw new Error(`document-kit: the reading guide cannot represent a ${block.type} block`)
    }
  }))
}

// These two writers support rectangular, text-only grids. Reject complex
// layouts explicitly instead of shifting a choice into a different column.
export function guideRows(table: TableBlock): string[][] {
  const width = table.rows[0]?.cells.length
  if (!width) throw new Error('document-kit: a guide table needs a row of cells')
  return table.rows.map(row => {
    if (row.cells.length !== width) throw new Error('document-kit: guide tables require equal row widths')
    return row.cells.map(cell => {
      if (cell === null || isRichText(cell)) return plainText(cell)
      if (cell.blocks?.length || (cell.colSpan ?? 1) !== 1 || (cell.rowSpan ?? 1) !== 1)
        throw new Error('document-kit: merged or nested guide table cells are unsupported')
      return plainText(cell.content)
    })
  })
}

export function guideImageUrl(image: ImageData): string {
  return `data:image/${resolveImage(image).format};base64,${base64(image.bytes)}`
}

export function figureCaption(figure: FigureBlock): string {
  return plainText(figure.caption?.text)
}
