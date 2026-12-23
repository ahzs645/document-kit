import { strToU8, zipSync } from 'fflate'
import { describe, expect, it } from 'vitest'
import { acceptedText, originalText, readWordReview, WordFileError } from '../../src/word-review'
import { buildWordFile, commentsXml, deleted, deletedRun, inserted, run, stampOf } from './build'

const readOne = (body: string, parts = {}, links = {}) => readWordReview(buildWordFile(body, parts, links))

describe('readWordReview', () => {
  it('keeps both sides of a tracked change with its author and date', () => {
    const { paragraphs } = readOne(
      `<w:p>${run('The soil ')}${deleted(1, 'Reviewer One', deletedRun('was'))}${inserted(2, 'Reviewer One', run('is'))}${run(' dry.')}</w:p>`,
    )
    const paragraph = paragraphs[0]!
    expect(originalText(paragraph)).toBe('The soil was dry.')
    expect(acceptedText(paragraph)).toBe('The soil is dry.')
    expect(paragraph.pieces[1]).toMatchObject({ text: 'was', revisions: [{ kind: 'delete', id: '1', author: 'Reviewer One', date: '2026-03-02T10:00:00Z' }] })
  })

  it('joins text that Word split across runs', () => {
    const { paragraphs } = readOne(`<w:p>${run('The s')}<w:proofErr w:type="spellStart"/>${run('oil')}${run(' was')}<w:r><w:tab/><w:t>dry</w:t></w:r></w:p>`)
    expect(paragraphs[0]!.pieces).toHaveLength(1)
    expect(paragraphs[0]!.pieces[0]!.text).toBe('The soil was\tdry')
  })

  it('pairs the two ends of a move by the name of its range', () => {
    const { paragraphs } = readOne(
      `<w:p><w:moveFromRangeStart w:id="1" w:author="Reviewer One" w:name="move1"/><w:moveFrom ${stampOf(2, 'Reviewer One')}>${run('Moved.')}</w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>` +
        `<w:p>${run('Here. ')}<w:moveToRangeStart w:id="3" w:author="Reviewer One" w:name="move1"/><w:moveTo ${stampOf(4, 'Reviewer One')}>${run('Moved.')}</w:moveTo><w:moveToRangeEnd w:id="3"/></w:p>`,
    )
    expect(paragraphs[0]!.pieces[0]!.revisions[0]).toMatchObject({ kind: 'moveFrom', move: 'move1' })
    expect(paragraphs[1]!.pieces[1]!.revisions[0]).toMatchObject({ kind: 'moveTo', move: 'move1' })
    expect(acceptedText(paragraphs[0]!)).toBe('')
    expect(originalText(paragraphs[1]!)).toBe('Here. ')
  })

  it('reads text one person added and another deleted', () => {
    const { paragraphs } = readOne(`<w:p>${inserted(1, 'Reviewer One', `${run('new ')}${deleted(2, 'Reviewer Two', deletedRun('words'))}`)}</w:p>`)
    expect(paragraphs[0]!.pieces.map(({ revisions }) => revisions.map(({ kind }) => kind))).toEqual([['insert'], ['insert', 'delete']])
    expect(originalText(paragraphs[0]!)).toBe('')
    expect(acceptedText(paragraphs[0]!)).toBe('new ')
  })

  it('says what a formatting change changed, and leaves out what cannot be seen', () => {
    const change = (now: string, before: string) =>
      `<w:r><w:rPr>${now}<w:rPrChange ${stampOf(1, 'Reviewer One')}><w:rPr>${before}</w:rPr></w:rPrChange></w:rPr><w:t>word</w:t></w:r>`
    const { paragraphs } = readOne(`<w:p>${change('<w:i/><w:color w:val="FF0000"/>', '')}</w:p><w:p>${change('<w:lang w:val="en-GB"/>', '')}</w:p>`)
    expect(paragraphs[0]!.pieces[0]!.formatRevision).toMatchObject({ author: 'Reviewer One', before: { italic: false }, changed: ['italics', 'colour'] })
    expect(paragraphs[1]!.pieces[0]!.formatRevision).toBeUndefined()
  })

  it('reads a paragraph break that was added or deleted', () => {
    const { paragraphs } = readOne(
      `<w:p><w:pPr><w:rPr><w:ins ${stampOf(1, 'Reviewer One')}/></w:rPr></w:pPr>${run('One.')}</w:p><w:p><w:pPr><w:rPr><w:del ${stampOf(2, 'Reviewer One')}/></w:rPr></w:pPr>${run('Two.')}</w:p>`,
    )
    expect(paragraphs.map(({ breakRevisions }) => breakRevisions[0]?.kind)).toEqual(['insert', 'delete'])
  })

  it('reads overlapping and nested comments at their exact passages', () => {
    const { comments, paragraphs } = readOne(
      `<w:p><w:commentRangeStart w:id="0"/>${run('One ')}<w:commentRangeStart w:id="1"/>${run('two ')}<w:commentRangeStart w:id="2"/>${run('three')}<w:commentRangeEnd w:id="2"/><w:commentRangeEnd w:id="0"/>${run(' four')}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
      { 'word/comments.xml': commentsXml([0, 1, 2].map((id) => `<w:comment w:id="${id}" w:author="Reviewer One" w:initials="RO" w:date="2026-03-01T09:00:00Z"><w:p>${run(`Comment ${id}`)}</w:p><w:p>${run('Second line')}</w:p></w:comment>`).join('')) },
    )
    const text = originalText(paragraphs[0]!)
    expect(comments.map(({ range }) => text.slice(range!.start.offset, range!.end.offset))).toEqual(['One two three', 'two three four', 'three'])
    expect(comments[0]).toMatchObject({ author: 'Reviewer One', initials: 'RO', text: 'Comment 0\nSecond line', resolved: false })
  })

  it('reads replies and resolved threads from the extended part', () => {
    const { comments } = readOne(
      `<w:p><w:commentRangeStart w:id="0"/>${run('Passage')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
      {
        'word/comments.xml': commentsXml(
          `<w:comment w:id="0" w:author="Reviewer One"><w:p w14:paraId="00000001">${run('First')}</w:p><w:p w14:paraId="0000000A">${run('part')}</w:p></w:comment><w:comment w:id="1" w:author="Reviewer Two"><w:p w14:paraId="0000000B">${run('Reply')}</w:p></w:comment>`,
        ),
        'word/commentsExtended.xml': `<?xml version="1.0"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="0000000A" w15:done="1"/><w15:commentEx w15:paraId="0000000B" w15:paraIdParent="0000000A" w15:done="1"/></w15:commentsEx>`,
      },
    )
    expect(comments[0]).toMatchObject({ resolved: true })
    // The reply has no place of its own in the text, so it takes its thread's.
    expect(comments[1]).toMatchObject({ parentId: '0', author: 'Reviewer Two', range: comments[0]!.range })
  })

  it('takes a date that is none as no date', () => {
    // LibreOffice writes this for a comment made without one.
    const { comments, paragraphs } = readOne(`<w:p><w:ins w:id="1" w:author="Reviewer One" w:date="0-00-00T00:00:00Z">${run('Text')}</w:ins></w:p>`, {
      'word/comments.xml': commentsXml(`<w:comment w:id="7" w:author="Reviewer One" w:date="0-00-00T00:00:00Z"><w:p>${run('When?')}</w:p></w:comment>`),
    })
    expect(comments[0]).not.toHaveProperty('date')
    expect(paragraphs[0]!.pieces[0]!.revisions[0]).not.toHaveProperty('date')
  })

  it('keeps a comment whose place is lost', () => {
    const { comments } = readOne(`<w:p>${run('Text')}</w:p>`, {
      'word/comments.xml': commentsXml(`<w:comment w:id="7" w:author="Reviewer One"><w:p>${run('Where?')}</w:p></w:comment>`),
    })
    expect(comments).toHaveLength(1)
    expect(comments[0]!.range).toBeUndefined()
  })

  it('places a comment that spans paragraphs, and marks between them', () => {
    const { comments, paragraphs } = readOne(
      `<w:bookmarkStart w:id="5" w:name="_mark"/><w:p>${run('One ')}<w:commentRangeStart w:id="0"/>${run('two')}</w:p><w:p>${run('Three')}<w:commentRangeEnd w:id="0"/>${run(' four')}</w:p><w:bookmarkEnd w:id="5"/>`,
      { 'word/comments.xml': commentsXml(`<w:comment w:id="0"><w:p>${run('x')}</w:p></w:comment>`) },
    )
    expect(comments[0]!.range).toEqual({ start: { paragraph: 0, offset: 4 }, end: { paragraph: 1, offset: 5 } })
    expect(paragraphs[0]!.marks).toEqual([{ name: '_mark', start: 0 }])
    expect(paragraphs[1]!.markEnds).toEqual([{ name: '_mark', offset: 10 }])
  })

  it('knows a table cell by its row and column, and a row that was added', () => {
    const cell = (text: string, properties = '') => `<w:tc>${properties}<w:p>${run(text)}</w:p></w:tc>`
    const { paragraphs } = readOne(
      `<w:tbl><w:tr>${cell('a', '<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>')}${cell('b')}</w:tr><w:tr><w:trPr><w:ins ${stampOf(1, 'Reviewer One')}/></w:trPr>${cell('c')}${cell('d')}</w:tr></w:tbl><w:p/>`,
    )
    expect(paragraphs.map(({ place }) => place)).toMatchObject([
      { kind: 'cell', table: 0, row: 0, column: 0 },
      { kind: 'cell', row: 0, column: 2 },
      { kind: 'cell', row: 1, column: 0, rowRevision: { kind: 'insert' } },
      { kind: 'cell', row: 1, column: 1 },
      { kind: 'body' },
    ])
  })

  it('reads through content controls, links, fields and alternate content', () => {
    const { paragraphs } = readOne(
      `<w:sdt><w:sdtContent><w:p>${run('In a ')}<w:sdt><w:sdtContent>${run('control')}</w:sdtContent></w:sdt></w:p></w:sdtContent></w:sdt>` +
        `<w:p><w:hyperlink r:id="rId9">${run('link')}</w:hyperlink></w:p>` +
        `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> HYPERLINK "https://example.org/a" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('field')}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
      {},
      { rId9: 'https://example.org/' },
    )
    expect(paragraphs.map(originalText)).toEqual(['In a control', 'link', 'field'])
    expect(paragraphs[1]!.pieces[0]!.link).toBe('https://example.org/')
    expect(paragraphs[2]!.pieces[0]!.link).toBe('https://example.org/a')
  })

  it('gives an equation as one character, before and after changes inside it', () => {
    const { paragraphs } = readOne(
      `<w:p>${run('So ')}<m:oMath><m:r><m:t>x=</m:t></m:r>${deleted(1, 'Reviewer One', '<m:r><m:t>1</m:t></m:r>')}${inserted(2, 'Reviewer One', '<m:r><m:t>2</m:t></m:r>')}</m:oMath></w:p>`,
    )
    const math = paragraphs[0]!.pieces[1]!
    expect(math).toMatchObject({ kind: 'math', text: '\uFFFC' })
    expect(math.math).toContain('<m:t>2</m:t>')
    expect(math.math).not.toContain('<m:t>1</m:t>')
    expect(math.mathBefore).toContain('<m:t>1</m:t>')
    expect(math.mathRevisions).toHaveLength(2)
  })

  it('reads footnotes where they stand, and names text it cannot place', () => {
    const { paragraphs, notes, losses } = readOne(
      `<w:p>${run('Text')}<w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p>${run('In a box')}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p><w:altChunk r:id="rId5"/>`,
      { 'word/footnotes.xml': commentsXml(`<w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote><w:footnote w:id="2"><w:p>${run('The note.')}</w:p></w:footnote>`).replace(/w:comments/g, 'w:footnotes') },
    )
    expect(paragraphs[0]!.pieces[1]).toMatchObject({ kind: 'note', noteId: '2', noteKind: 'footnote' })
    expect(notes).toEqual([{ id: '2', kind: 'footnote', text: 'The note.' }])
    expect(losses.map(({ kind }) => kind)).toEqual(['textBox', 'embeddedDocument'])
  })

  it('refuses files that are not Word, are damaged or unpack to too much', () => {
    const codeOf = (bytes: Uint8Array) => {
      try {
        readWordReview(bytes)
        return undefined
      } catch (error) {
        return error instanceof WordFileError ? error.code : error
      }
    }
    expect(codeOf(strToU8('not a zip at all, only some text'))).toBe('NOT_WORD')
    expect(codeOf(zipSync({ 'a.txt': strToU8('hello') }))).toMatch(/NOT_WORD|DAMAGED/)
    expect(codeOf(Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...new Array<number>(600).fill(0)]))).toBe('PROTECTED')
    const whole = buildWordFile(`<w:p>${run('Text '.repeat(400))}</w:p>`)
    expect(codeOf(whole.slice(0, Math.floor(whole.length / 2)))).toBe('DAMAGED')
    const bomb = zipSync({ 'word/document.xml': new Uint8Array(140 * 1024 * 1024) }, { level: 9 })
    expect(codeOf(bomb)).toBe('TOO_LARGE')
  })

  it('reads no outside entity and does not unfold a pile of entities', () => {
    const attack = (declarations: string, text: string) => {
      const file = buildWordFile('', {
        'word/document.xml': `<?xml version="1.0"?><!DOCTYPE d [${declarations}]><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`,
      })
      try {
        return readWordReview(file).paragraphs.map(originalText).join('')
      } catch (error) {
        expect(error).toBeInstanceOf(WordFileError)
        return ''
      }
    }
    expect(attack('<!ENTITY x SYSTEM "file:///etc/passwd">', 'a&x;b')).not.toContain('root:')
    const pile = Array.from({ length: 12 }, (_, index) => `<!ENTITY e${index + 1} "${`&e${index};`.repeat(10)}">`).join('')
    expect(attack(`<!ENTITY e0 "ha">${pile}`, '&e12;').length).toBeLessThan(2_000_000)
  })
})
