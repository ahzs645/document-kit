import { reportField } from 'document-kit'
import { writeDocx } from 'document-kit/docx'
import { openWordEditor, readReportEdits } from 'document-kit/word-review'

export default async function run() {
  const fields = [{ key: 'title', value: 'Report' }, { key: 'count', value: '12' }]
  const bytes = await writeDocx({ sections: [{ body: [
    { type: 'heading', level: 1, ...reportField(fields[0]) },
    { type: 'table', rows: [{ cells: [reportField(fields[1])] }] }
  ] }] })
  const editor = openWordEditor(bytes)
  editor.insertText(1, 1, [{ text: '0' }], { author: 'Editor' })
  const changes = readReportEdits(editor.save(), fields, { strict: true, revisions: 'accepted' })
  if (changes.length !== 1 || changes[0].key !== 'count' || changes[0].after !== '102') throw new Error('Wrong report edit')
  return changes[0]
}
