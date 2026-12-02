import { base64 } from '../html/css'
import { resolveImage } from '../model/image'
import { plainText } from '../model/inline'
import { expandDocument } from '../model/custom'
import type { Block, Document, FigureBlock, ImageData } from '../model/types'

type GuideBlock = Extract<Block, { type: 'heading' | 'paragraph' | 'figure' | 'list' | 'toc' | 'pageBreak' | 'spacer' }>

/** Guide writers share the same body order and reject blocks they cannot represent. */
export function guideBlocks(source: Document): GuideBlock[] {
  return expandDocument(source).sections.flatMap(section => section.body.map(block => {
    switch (block.type) {
      case 'heading': case 'paragraph': case 'figure': case 'list': case 'toc': case 'pageBreak': case 'spacer': return block
      default: throw new Error(`document-kit: the reading guide cannot represent a ${block.type} block`)
    }
  }))
}

export function guideImageUrl(image: ImageData): string {
  return `data:image/${resolveImage(image).format};base64,${base64(image.bytes)}`
}

export function figureCaption(figure: FigureBlock): string {
  return plainText(figure.caption?.text)
}
