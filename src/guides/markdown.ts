import { inlines, isRichText, plainText } from '../model/inline'
import type { Document, ListItem, RichText } from '../model/types'
import { figureCaption, guideBlocks, guideImageUrl, guideRows } from './blocks'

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
      case 'paragraph': return [
        block.disclosure ? `**${escape(block.disclosure)}**` : '',
        inlines(block.content).some(run => typeof run !== 'string' && run.type === 'text' && run.link)
          ? inlines(block.content).map(run => {
            const label = escape(plainText(run))
            if (typeof run === 'string' || run.type !== 'text' || !run.link || !/^(https?:\/\/|#|\/(?![\/\\]))/i.test(run.link)) return label
            const url = run.link.replace(/[\s<>()\\]/g, char => encodeURIComponent(char).replace('(', '%28').replace(')', '%29'))
            return `[${label}](${url})`
          }).join('')
          : escape(plainText(block.content)),
      ]
      case 'table': {
        const rows = guideRows(block)
        if (block.rows[0]?.role !== 'header') rows.unshift(rows[0]!.map(() => ''))
        const lines = rows.map(row => '| ' + row.map(value => inline(value.replace(/[\r\n]+/g, ' '))).join(' | ') + ' |')
        lines.splice(1, 0, '| ' + rows[0]!.map(() => '---').join(' | ') + ' |')
        return [escape(plainText(block.caption?.text)), lines.join('\n'), escape(plainText(block.note))]
      }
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
