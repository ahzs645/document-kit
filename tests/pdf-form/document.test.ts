// The Word document that looks like a PDF form (`pdfFormDocument`), written and laid out. Made-up forms throughout.
import { describe, expect, it } from 'vitest'

import { writeDocx } from '../../src/docx'
import { createFontProvider, layoutDocx } from '../../src/layout'
import { text, type ImageData } from '../../src/model'
import { pdfFormDocument, pdfFormIssues, readPdfForm, type PdfFormAnswer, type PdfFormDocumentOptions } from '../../src/pdf-form'
import { makePng, readPackage } from '../docx/helpers'
import { diskLoader } from '../layout/sample'
import { formPdf, states } from './sample'

const fonts = createFontProvider(diskLoader)
const picture: ImageData = { bytes: makePng(8, 10, [240, 240, 240]) }
const form = readPdfForm(
  formPdf([
    {
      widgets: [
        '/FT /Tx /T (name) /Rect [72 700 272 716]',
        '/FT /Tx /T (id) /MaxLen 6 /Rect [300 700 400 716]',
        '/FT /Tx /T (notes) /Ff 4096 /Rect [72 600 272 660]',
        `/FT /Btn /T (agree) /Rect [72 560 84 572] ${states('Yes')}`,
        `/FT /Btn /T (other) /Rect [92 560 104 572] ${states('Yes')}`,
        '/FT /Tx /T (secret) /F 2 /Rect [72 500 272 516]',
      ],
    },
    { widgets: ['/FT /Tx /T (side) /Rect [100 200 120 400]'], page: '/MediaBox [0 0 612 792] /Rotate 90' },
  ]),
)
const make = (answers: Record<string, PdfFormAnswer>, options?: PdfFormDocumentOptions) => pdfFormDocument(form, [picture, picture], answers, options)
const xmlOf = async (answers: Record<string, PdfFormAnswer>, options?: PdfFormDocumentOptions) =>
  readPackage(await writeDocx(make(answers, options).document)).text('word/document.xml')

describe('the Word overlay of a PDF form', () => {
  it('has a page of each page\'s size with its picture behind, and lays out to as many pages', async () => {
    const laid = await layoutDocx(await writeDocx(make({ '0:0': 'Ada Example', '1:0': 'Side' }).document), { fonts })
    const pdf = laid.toPdf()
    expect(pdf.pageCount).toBe(2)
    expect(pdf.pageSizes.map((s) => [Math.round(s.widthPt), Math.round(s.heightPt)])).toEqual([[612, 792], [792, 612]])
    expect((await xmlOf({})).match(/behindDoc="1"/g)).toHaveLength(2)
  })

  it('sets each answer in its field\'s box', async () => {
    const laid = await layoutDocx(await writeDocx(make({ '0:0': 'Ada Example', '0:3': true, '1:0': 'Side' }).document), { fonts })
    const at = (page: number, t: string) => laid.pageLines[page]!.find((l) => l.text === t)!
    expect(at(0, 'Ada Example').x).toBeCloseTo(73.1, 1)
    expect(at(0, 'Ada Example').y).toBeGreaterThan(76)
    expect(at(0, 'Ada Example').y).toBeLessThanOrEqual(92)
    expect(at(0, 'X').x).toBeGreaterThan(72)
    expect(at(0, 'X').x).toBeLessThan(84)
    expect(at(1, 'Side').x).toBeCloseTo(201.1, 1)
  })

  it('frames every shown text field to type in, and only the ticked boxes unless outlined', async () => {
    const count = (xml: string) => xml.match(/<w:framePr /g)?.length ?? 0
    expect(count(await xmlOf({}))).toBe(4)
    expect(count(await xmlOf({ '0:3': true, '0:4': false }))).toBe(5)
    const outlined = await xmlOf({}, { outline: true })
    expect(count(outlined)).toBe(6)
    expect(outlined).toContain('9CC3FF')
  })

  it('keeps a template\'s tags whole, each in a run of its own', async () => {
    const xml = await xmlOf({ '0:3': [text('<<cs_{agree}>>'), text('X', { bold: true }), text('<<es_>>')] })
    expect(xml).toMatch(/cs_\{agree\}&gt;&gt;<\/w:t><\/w:r><w:r>.*?<w:b\/>.*?>X<\/w:t><\/w:r><w:r>.*?es_/s)
  })

  it('puts an answer with line breaks on the one line of a one-line field', async () => {
    const xml = await xmlOf({ '0:0': '12 Example Rd\nSampletown', '0:2': 'One\nTwo' })
    expect(xml).toContain('12 Example Rd Sampletown')
    expect(xml.match(/<w:br\/>/g)).toHaveLength(1)
  })
})

describe('what does not go in as given', () => {
  const kinds = (answers: Record<string, PdfFormAnswer>, options?: PdfFormDocumentOptions) => make(answers, options).issues.map((i) => [i.kind, i.id])

  it('says nothing when every answer fits', () => {
    expect(kinds({ '0:0': 'Ada Example', '0:1': '123456', '0:2': 'A short note.', '0:3': true, '0:5': '', '9:9': '' })).toEqual([])
  })

  it('names an answer longer than its box, or than its field takes', () => {
    expect(kinds({ '0:0': 'A made-up name that is a good deal longer than the box it has to go in' })).toEqual([['overflow', '0:0']])
    expect(kinds({ '0:1': '1234567' })).toEqual([['tooLong', '0:1']])
    expect(kinds({ '0:2': 'Several words of a made-up note. '.repeat(12) })).toEqual([['overflow', '0:2']])
    expect(kinds({ '0:0': 'W'.repeat(60) })).toEqual([['overflow', '0:0']])
  })

  it('finds the same without making the document', () => {
    const answers = { '7:0': 'Nowhere', '0:5': 'Kept back', '0:0': 'W'.repeat(60), '0:1': '1234567', '0:2': 'A short note.', '0:3': true }
    expect(pdfFormIssues(form, answers)).toEqual(make(answers).issues)
    expect(pdfFormIssues(form, answers).map((i) => i.id)).toEqual(['7:0', '0:0', '0:1', '0:5'])
  })

  it('leaves out an answer to a field that is hidden or not there, and says so', async () => {
    expect(kinds({ '0:5': 'Kept back', '7:0': 'Nowhere' })).toEqual([['unknownField', '7:0'], ['hidden', '0:5']])
    expect(await xmlOf({ '0:5': 'Kept back' })).not.toContain('Kept back')
  })

  it('stops at pictures that are not one a page, and at a tick for a text field', () => {
    expect(() => pdfFormDocument(form, [picture])).toThrow('2 pages and 1 page pictures')
    expect(() => make({ '0:0': true })).toThrow('its answer is text')
  })
})
