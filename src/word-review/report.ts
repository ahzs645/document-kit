import { reportBookmark, type ReportField } from '../model/reportFields'
import { readWordReview } from './read'
import { acceptedText, originalText } from './views'

export type ReportEdit = { readonly key: string; readonly before: string; readonly after: string }
export type ReportReadOptions = {
  /** Strict mode rejects extra text paragraphs and changes in reading order. */
  strict?: boolean
  /** By default resolve tracked text changes in Word first. */
  revisions?: 'reject' | 'accepted' | 'original'
}

/**
 * Read edits to whole paragraphs, including list items and simple table cells.
 * Keys come only from the caller. No document-provided paths are interpreted.
 * Validate the entire set before handing back any changes.
 */
export function readReportEdits(bytes: Uint8Array, fields: readonly ReportField[], options: ReportReadOptions = {}): ReportEdit[] {
  const pending = new Map<string, ReportField>()
  const keys = new Set<string>()
  for (const field of fields) {
    const name = reportBookmark(field)
    if (pending.has(name) || keys.has(field.key)) throw new Error('Duplicate report field: ' + field.key)
    pending.set(name, field)
    keys.add(field.key)
  }
  if (!pending.size) throw new Error('Expected report fields')
  const report = readWordReview(bytes)
  if (options.strict && report.losses.some(loss => ['embeddedDocument', 'unreadable', 'textBox'].includes(loss.kind)))
    throw new Error('Unsupported content in report body')
  const changes: ReportEdit[] = []
  let index = 0
  for (const p of report.paragraphs) {
    const marks = p.marks.filter(m => m.name.startsWith('dkField_'))
    const mark = marks[0]
    if (!mark) {
      if (options.strict && p.pieces.some(piece => piece.text.length))
        throw new Error('Unbound text or object in paragraph ' + (p.index + 1))
      continue
    }
    const field = pending.get(mark.name)
    if (!field || marks.length !== 1 || mark.end === undefined)
      throw new Error('Report fields changed or do not match the source in paragraph ' + (p.index + 1))
    if (options.strict && field.key !== fields[index]?.key) throw new Error('Report fields reordered: ' + field.key)
    if (p.breakRevisions.length || (p.place.kind === 'cell' && p.place.rowRevision) || p.pieces.some(piece => piece.kind !== 'text'))
      throw new Error('Structural change in report field: ' + field.key)
    if (options.revisions !== 'accepted' && options.revisions !== 'original' && p.pieces.some(piece => piece.revisions.length))
      throw new Error('Resolve tracked changes in report field: ' + field.key)
    // Word can move the edge of the bookmark past newly inserted words.
    // Each binding owns the whole paragraph, including those words.
    const after = options.revisions === 'original' ? originalText(p) : acceptedText(p)
    if (after !== field.value.replace(/\r\n?/g, '\n')) changes.push({ key: field.key, before: field.value, after })
    pending.delete(mark.name)
    index++
  }
  if (pending.size) throw new Error('Missing report field: ' + pending.values().next().value?.key)
  return changes
}
