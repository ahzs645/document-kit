import { describe, expect, it } from 'vitest'
import { acceptedText, openWordEditor, originalText, readWordReview } from '../../src/word-review'
import { buildWordFile, commentsXml, deleted, deletedRun, inserted, partText, run } from './build'

const at = (paragraph: number, offset: number) => ({ paragraph, offset })
const stamp = { author: 'Reviewer One', date: '2026-03-01T10:00:00Z' }

describe('openWordEditor', () => {
  it('leaves a file it only opens and saves with the same content', () => {
    const body = `<w:p><w:pPr><w:jc w:val="left"/></w:pPr>${run('A &amp; B &lt; C \u00b5 \u201cquoted\u201d', '<w:b/>')}<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p><w:sectPr/>`
    const file = buildWordFile(body)
    expect(partText(openWordEditor(file).save(), 'word/document.xml')).toBe(partText(file, 'word/document.xml'))
  })

  it('puts bookmarks around exact characters without changing the text', () => {
    const file = buildWordFile(`<w:p>${run('The soil was dry.', '<w:i/>')}</w:p><w:p/>`)
    const editor = openWordEditor(file)
    editor.addBookmarks([
      { name: '_a', start: at(0, 0), end: at(0, 17) },
      { name: '_b', start: at(0, 4), end: at(0, 8) },
      { name: '_empty', start: at(1, 0), end: at(1, 0) },
    ])
    const { paragraphs } = readWordReview(editor.save())
    expect(paragraphs[0]!.pieces).toHaveLength(1)
    expect(paragraphs[0]!.pieces[0]!.format.italic).toBe(true)
    expect(paragraphs[0]!.marks).toEqual([
      { name: '_a', start: 0, end: 17 },
      { name: '_b', start: 4, end: 8 },
    ])
    expect(paragraphs[1]!.marks).toEqual([{ name: '_empty', start: 0, end: 0 }])
  })

  it('writes comments, replies and resolved threads that read back the same', () => {
    const editor = openWordEditor(buildWordFile(`<w:p>${run('One two')}${run(' three', '<w:b/>')}</w:p><w:p>${run('Four')}</w:p>`))
    editor.addComments([
      { key: 'a', author: 'Reviewer One', date: stamp.date, text: 'Why?\nSecond line', resolved: true, range: { start: at(0, 4), end: at(1, 2) } },
      { key: 'b', author: 'Reviewer Two', text: 'Unrelated', range: { start: at(1, 1), end: at(1, 1) } },
      { key: 'c', parentKey: 'a', author: 'Student Example', initials: 'SE', text: 'Because.', resolved: true, range: { start: at(0, 0), end: at(0, 0) } },
      { key: 'd', parentKey: 'c', author: 'Reviewer One', text: 'I see.', resolved: true, range: { start: at(0, 0), end: at(0, 0) } },
    ])
    const saved = editor.save()
    const { comments, paragraphs } = readWordReview(saved)
    expect(paragraphs.map(originalText)).toEqual(['One two three', 'Four'])
    const root = comments.find(({ text }) => text.startsWith('Why?'))!
    expect(root).toMatchObject({ author: 'Reviewer One', initials: 'RO', date: stamp.date, text: 'Why?\nSecond line', resolved: true, range: { start: at(0, 4), end: at(1, 2) } })
    expect(comments.filter(({ parentId }) => parentId === root.id).map(({ text }) => text)).toEqual(['Because.', 'I see.'])
    expect(comments.find(({ text }) => text === 'Unrelated')).toMatchObject({ resolved: false, range: { start: at(1, 1), end: at(1, 1) } })
    expect(partText(saved, 'word/people.xml').match(/w15:person /g)).toHaveLength(3)
    expect(partText(saved, '[Content_Types].xml')).toContain('/word/commentsExtended.xml')
  })

  it('ends a comment before its replies, the way Word writes a thread', () => {
    const editor = openWordEditor(buildWordFile(`<w:p>${run('One two three')}</w:p>`))
    const range = { start: at(0, 4), end: at(0, 7) }
    editor.addComments([
      { key: 'a', author: 'Reviewer One', text: 'Why?', range },
      { key: 'b', parentKey: 'a', author: 'Student Example', text: 'Because.', range },
    ])
    const xml = partText(editor.save(), 'word/document.xml')
    expect([...xml.matchAll(/<w:comment(RangeStart|RangeEnd|Reference) w:id="(\d)"/g)].map(([, tag, id]) => `${tag} ${id}`)).toEqual([
      'RangeStart 0',
      'RangeStart 1',
      'RangeEnd 0',
      'Reference 0',
      'RangeEnd 1',
      'Reference 1',
    ])
  })

  it('writes no date that Word cannot read', () => {
    const dates = ['0-00-00T00:00:00Z', '2026-02-30T10:00:00Z', 'yesterday', '2026-03-01T10:00Z', '2026-03-01T10:00:00Z']
    const editor = openWordEditor(buildWordFile(`<w:p>${run('One two three')}</w:p>`))
    editor.addComments(dates.map((date, index) => ({ key: String(index), author: 'Reviewer One', date, text: date, range: { start: at(0, 0), end: at(0, 3) } })))
    editor.deleteText(0, 4, 7, { author: 'Reviewer One', date: dates[0]! })
    const saved = editor.save()
    expect(partText(saved, 'word/comments.xml').match(/w:date="[^"]*"/g)).toEqual(['w:date="2026-03-01T10:00:00Z"', 'w:date="2026-03-01T10:00:00Z"'])
    expect(partText(saved, 'word/document.xml')).not.toContain('w:date')
  })

  it('adds to comments that are already there', () => {
    const editor = openWordEditor(
      buildWordFile(`<w:p><w:commentRangeStart w:id="3"/>${run('Text')}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>`, {
        'word/comments.xml': commentsXml(`<w:comment w:id="3" w:author="Reviewer One"><w:p>${run('Old')}</w:p></w:comment>`),
      }),
    )
    editor.addComments([{ key: 'n', author: 'Reviewer Two', text: 'New', range: { start: at(0, 0), end: at(0, 4) } }])
    expect(readWordReview(editor.save()).comments.map(({ id, text }) => [id, text])).toEqual([
      ['3', 'Old'],
      ['4', 'New'],
    ])
  })

  it('writes tracked deletions and insertions inside a run', () => {
    const editor = openWordEditor(buildWordFile(`<w:p>${run('The soil was dry.', '<w:i/>')}</w:p>`))
    editor.deleteText(0, 9, 12, stamp)
    editor.insertText(0, 12, [{ text: 'is' }, { text: '2', format: { script: 'superscript' } }], stamp)
    const file = editor.save()
    const { paragraphs } = readWordReview(file)
    expect(originalText(paragraphs[0]!)).toBe('The soil was dry.')
    expect(acceptedText(paragraphs[0]!)).toBe('The soil is2 dry.')
    expect(paragraphs[0]!.pieces.find(({ text }) => text === 'is')!.format.italic).toBe(true)
    expect(partText(file, 'word/document.xml')).toContain('<w:delText xml:space="preserve">was</w:delText>')
  })

  it('writes inside text that is tracked already without nesting one insertion in another', () => {
    const editor = openWordEditor(buildWordFile(`<w:p>${inserted(1, 'Reviewer Two', run('abcd'))}${deleted(2, 'Reviewer Two', deletedRun('efgh'))}</w:p>`))
    editor.insertText(0, 6, [{ text: 'Y' }], stamp)
    editor.insertText(0, 2, [{ text: 'X' }], stamp)
    const { paragraphs } = readWordReview(editor.save())
    expect(paragraphs[0]!.pieces.map(({ text, revisions }) => [text, revisions.map(({ kind, author }) => `${kind} ${author}`)])).toEqual([
      ['ab', ['insert Reviewer Two']],
      ['X', ['insert Reviewer One']],
      ['cd', ['insert Reviewer Two']],
      ['ef', ['delete Reviewer Two']],
      ['Y', ['insert Reviewer One']],
      ['gh', ['delete Reviewer Two']],
    ])
  })

  it('writes whole paragraphs in and out', () => {
    const editor = openWordEditor(buildWordFile(`<w:tbl><w:tr><w:tc><w:p>${run('cell')}</w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:jc w:val="left"/></w:pPr>${run('One')}</w:p><w:p>${run('Two')}</w:p>`))
    editor.deleteParagraph(2, stamp)
    editor.insertParagraphAfter(1, [{ text: 'New one' }], stamp)
    editor.insertParagraphAfter(0, [{ text: 'in the cell' }], stamp)
    const { paragraphs } = readWordReview(editor.save())
    expect(paragraphs.map(acceptedText)).toEqual(['cell', 'in the cell', 'One', 'New one', ''])
    expect(paragraphs.map(({ breakRevisions }) => breakRevisions[0]?.kind)).toEqual([undefined, 'insert', undefined, 'insert', 'delete'])
    expect(paragraphs[1]!.place.kind).toBe('cell')
  })

  it('keeps properties, and replaces one of the same name', () => {
    const editor = openWordEditor(buildWordFile('<w:p/>'))
    editor.setProperties({ Version: 'one', Other: 'a & b' })
    const again = openWordEditor(editor.save())
    again.setProperties({ Version: 'two' })
    expect(readWordReview(again.save()).properties).toEqual({ Version: 'two', Other: 'a & b' })
  })
})
