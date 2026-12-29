import { describe, it, expect } from 'vitest'
import { reportField, type Document } from '../../src/model'
import { writeDocx } from '../../src/docx'
import { openWordEditor, readReportEdits, readWordReview } from '../../src/word-review'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'

const fields = ['Overview', 'A & B\nC\tD', 'Repeat', 'Repeat', 'Total', '42', ''].map((value, i) => ({ key: 'field.' + i, value }))
const at = (i: number) => reportField(fields[i]!)
const model: Document = { sections: [{ body: [
  { type: 'heading', level: 1, ...at(0) },
  { type: 'paragraph', ...at(1) },
  { type: 'list', items: [at(2), at(3)] },
  { type: 'table', rows: [{ cells: [at(4), at(5), at(6)] }] },
] }] }
const change = (bytes: Uint8Array, from: string, to: string) => {
  const parts = unzipSync(bytes)
  const path = 'word/document.xml'
  parts[path] = strToU8(strFromU8(parts[path]!).replace(from, to))
  return zipSync(parts)
}

describe('report fields in a Word master', () => {
  it('keeps lists, headings, breaks, blank cells and duplicate values distinct', async () => {
    const bytes = await writeDocx(model)
    expect(readReportEdits(bytes, fields, { strict: true })).toEqual([])
    const edited = change(change(bytes, '>42<', '>47<'), '>Repeat<', '>Revised<')
    expect(readReportEdits(edited, fields)).toEqual([
      { key: 'field.2', before: 'Repeat', after: 'Revised' }, { key: 'field.5', before: '42', after: '47' },
    ])
    expect(readWordReview(edited).paragraphs.filter(p => p.place.kind === 'cell')).toHaveLength(3)
  })
  it('rejects stale sources, missing, reordered and duplicate fields and structural edits', async () => {
    const bytes = await writeDocx(model)
    expect(() => readReportEdits(bytes, [...fields, fields[0]!])).toThrow(/Duplicate/)
    expect(() => readReportEdits(bytes, [...fields].reverse(), { strict: true })).toThrow(/reordered/)
    expect(() => readReportEdits(bytes, [{ key: 'field.0', value: 'Other' }, ...fields.slice(1)])).toThrow(/match/)
    expect(() => readReportEdits(bytes, [...fields, { key: 'extra', value: '' }])).toThrow(/Missing/)
    const extra = change(bytes, '<w:body>', '<w:body><w:p><w:r><w:t>New</w:t></w:r></w:p>')
    expect(() => readReportEdits(extra, fields, { strict: true })).toThrow(/Unbound/)
    expect(readReportEdits(extra, fields)).toEqual([])
    const embedded = change(bytes, '<w:body>', '<w:body><w:altChunk r:id="extra"/>')
    expect(() => readReportEdits(embedded, fields, { strict: true })).toThrow(/Unsupported/)
    await expect(writeDocx({ sections: [{ body: [{ type: 'table', rows: [{ cells: [{ ...at(1), blocks: [{ type: 'paragraph', content: 'test' }] }] }] }] }] })).rejects.toThrow(/text cell/)
  })
  it('requires an explicit choice for tracked edits', async () => {
    const editor = openWordEditor(await writeDocx(model))
    editor.insertText(0, 4, [{ text: 'NEW' }], { author: 'Editor' })
    const bytes = editor.save()
    expect(() => readReportEdits(bytes, fields)).toThrow(/tracked/)
    expect(readReportEdits(bytes, fields, { revisions: 'original' })).toEqual([])
    expect(readReportEdits(bytes, fields, { revisions: 'accepted' })).toEqual([{ key: 'field.0', before: 'Overview', after: 'OverNEWview' }])
  })
})
