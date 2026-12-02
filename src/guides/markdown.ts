import { plainText } from '../model/inline'
import type { Document } from '../model/types'
import { figureCaption, guideBlocks, guideImageUrl } from './blocks'

const inline = (text: string): string => text.replace(/([\\`*_[\]<>|~])/g, '\\$1')
const escape = (text: string): string => inline(text)
  .replace(/^(\s*)([#>+=-])/gm, '$1\\$2')
  .replace(/^(\s*\d+)([.)])/gm, '$1\\$2')

/** Markdown keeps authored text literal and figures self-contained. */
export function writeMarkdown(source: Document): string {
  return guideBlocks(source).flatMap(block => {
    switch (block.type) {
      case 'heading': return [`${'#'.repeat(block.level)} ${inline(plainText(block.content)).replaceAll('\n', ' ')}`]
      case 'paragraph': return [escape(plainText(block.content))]
      case 'figure': return [
        block.image ? `![${escape(block.alt ?? '')}](${guideImageUrl(block.image)})` : escape(plainText(block.placeholder)),
        escape(figureCaption(block)), escape(plainText(block.note)),
      ]
      // Markdown renderers supply their own outline. Page furniture belongs to paged exports.
      default: return []
    }
  }).filter(Boolean).join('\n\n') + '\n'
}
