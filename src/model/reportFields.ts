import type { Inline } from './types'

/** One plain-text value to bring back from a Word master. */
export type ReportField = { readonly key: string; readonly value: string }

/** A Word-safe name. Checksums catch accidental changes to the companion source, not tampering. */
export function reportBookmark({ key, value }: ReportField): string {
  if (!key || typeof key !== 'string' || typeof value !== 'string') throw new Error('Invalid report field')
  function checksum(s: string): string {
    let n = 2166136261
    for (let i = 0; i < s.length; i++) n = Math.imul(n ^ s.charCodeAt(i), 16777619)
    return (n >>> 0).toString(36)
  }
  return 'dkField_' + checksum(key) + '_' + checksum(value)
}

/** Spread into a heading, paragraph, list item or simple table cell. */
export function reportField(field: ReportField): { bookmark: string; content: Inline[] } {
  const bookmark = reportBookmark(field)
  const content: Inline[] = field.value.split(/(\r\n?|\n|\t)/).map((s, i) =>
    i % 2 === 0 ? s : s === '\t' ? { type: 'tab' } : { type: 'break' })
  return { bookmark, content }
}
