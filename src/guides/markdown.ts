import { inlines, isRichText, plainText } from '../model/inline'
import type { Document, ListItem, RichText } from '../model/types'
import { figureCaption, guideBlocks, guideImageUrl } from './blocks'

const inline = (text: string): string => text.replace(/([\\`*_[\]<>|~])/g, '\\$1')
const escape = (text: string): string => inline(text)
  .replace(/^(\s*)([#>+=-])/gm, '$1\\$2')
  .replace(/^(\s*\d+)([.)])/gm, '$1\\$2')

function markdownList(items: readonly (ListItem | RichText)[], ordered = false, start = 1, depth = 0): string {
  return items.map((value, index) => {
    const item = isRichText(value) ? { content: value } : value
    const prefix = `${'  '.repeat(depth)}${ordered ? `${start + index}.` : '-'} `
    const content = inlines(item.content).map((run, position) => {
      if (typeof run !== 'string' && run.type === 'checkbox' && position === 0 && !ordered) return run.checked ? '[x] ' : '[ ] '
      const text = inline(plainText(run)).replaceAll('\n', ' ')
      return typeof run !== 'string' && run.type === 'text' && run.bold && text ? `**${text}**` : text
    }).join('')
    const children = item.items?.length ? `\n${markdownList(item.items, item.ordered ?? ordered, 1, depth + 1)}` : ''
    return prefix + content + children
  }).join('\n')
}

/** Markdown keeps authored text literal and figures self-contained. */
export function writeMarkdown(source: Document): string {
  return guideBlocks(source).flatMap(block => {
    switch (block.type) {
      case 'heading': return [`${'#'.repeat(block.level)} ${inline(plainText(block.content)).replaceAll('\n', ' ')}`]
      case 'paragraph': return [escape(plainText(block.content))]
      case 'list': return [markdownList(block.items, block.ordered, block.start)]
      case 'figure': return [
        block.image ? `![${escape(block.alt ?? '')}](${guideImageUrl(block.image)})` : escape(plainText(block.placeholder)),
        escape(figureCaption(block)), escape(plainText(block.note)),
      ]
      // Markdown renderers supply their own outline. Page furniture belongs to paged exports.
      default: return []
    }
  }).filter(Boolean).join('\n\n') + '\n'
}
