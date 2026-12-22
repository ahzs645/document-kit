import { strFromU8, unzipSync } from 'fflate'
import { describe, expect, it } from 'vitest'

import { writeDocx } from '../../src/docx'
import { writeHtml } from '../../src/html'
import { createFontProvider, docxToPdf } from '../../src/layout'
import { darkColor, darkDocument, document, heading, paragraph, section, text, type Document } from '../../src/model'
import { pageDrawings } from '../layout/pdf'
import { diskLoader } from '../layout/sample'

const light = (hex: string) => {
  const [r, g, b] = [0, 2, 4].map((at) => {
    const v = parseInt(hex.slice(at, at + 2), 16) / 255
    return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4
  }) as [number, number, number]
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}
const contrast = (a: string, b: string) => {
  const [x, y] = [light(a), light(b)]
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)
}
const sample = (): Document =>
  document([
    section([
      heading(1, 'A made-up report'),
      paragraph([text('Plain, '), text('muted, ', { color: '666666' }), text('marked', { highlight: 'yellow' })]),
      { type: 'table', rows: [{ role: 'header', cells: ['Name'] }, { cells: [{ content: 'Oak', shading: 'f0f2f5' }] }] },
    ]),
  ])

describe('a dark page', () => {
  it('turns white to the page, black to the ink, and keeps a hue', () => {
    const turn = darkColor()
    expect(turn('ffffff')).toBe('0c0e11')
    expect(turn('#000')).toBe('f1f3f5')
    const green = turn('14532d', 'text')
    const [r, g, b] = [0, 2, 4].map((at) => parseInt(green.slice(at, at + 2), 16)) as [number, number, number]
    expect(g).toBeGreaterThan(r)
    expect(g).toBeGreaterThan(b)
    expect(turn('auto')).toBe('auto')
  })

  it('keeps text readable that was readable on white', () => {
    const turn = darkColor()
    for (const hex of ['1a1a1a', '666666', '8a8a8a', 'b91c1c', '1d4ed8', '92400e', '166534', '7c3aed'])
      expect(contrast(turn(hex, 'text'), '0c0e11'), hex).toBeGreaterThanOrEqual(4.99)
    // Body ink is as strong as it was on white, not a dull grey.
    for (const hex of ['1a1a1a', '333333', '166534'])
      expect(contrast(turn(hex, 'text'), '0c0e11'), hex).toBeGreaterThanOrEqual(contrast(hex, 'ffffff') * 0.98)
  })

  it('keeps a pale band close to the page, and white text on a deep fill readable', () => {
    const turn = darkColor()
    expect(contrast(turn('f0f2f5'), '0c0e11')).toBeLessThan(1.4)
    expect(contrast(turn('ffffff', 'text'), turn('14532d'))).toBeGreaterThan(4.5)
  })

  it('leaves the document it was given as it was', () => {
    const given = sample()
    const before = JSON.stringify(given)
    darkDocument(given)
    expect(JSON.stringify(given)).toBe(before)
  })

  it('sets dark text on a bright highlight, and swaps pictures when asked', () => {
    const image = { bytes: new Uint8Array([1]), width: 1, height: 1 }
    const other = { ...image, bytes: new Uint8Array([2]) }
    const made = document([
      section([paragraph([text('marked', { highlight: 'yellow' }), { type: 'image', image, width: 1, height: 1 }])]),
    ])
    const content = (dark: Document) => (dark.sections[0]!.body[0] as unknown as { content: unknown[] }).content
    expect(content(darkDocument(made))).toEqual([
      expect.objectContaining({ color: '111111' }),
      expect.objectContaining({ image }),
    ])
    expect(content(darkDocument(made, { picture: () => other }))[1]).toEqual(expect.objectContaining({ image: other }))
  })

  it('paints the page in the Word file, the PDF and the HTML page', async () => {
    const dark = darkDocument(sample())
    const docx = await writeDocx(dark)
    const part = strFromU8(unzipSync(docx)['word/document.xml']!)
    expect(part).toMatch(/<w:background w:color="0C0E11"/i)
    const { bytes } = await docxToPdf(docx, { fonts: createFontProvider(diskLoader) })
    const [page] = pageDrawings(bytes)
    // The first thing drawn is the page's colour over the whole sheet.
    const fill = /([\d.]+) ([\d.]+) ([\d.]+) rg[\s\S]*?([\d.]+) ([\d.]+) re/.exec(page!)!
    expect(fill.slice(1, 4).map((v) => Math.round(Number(v) * 255))).toEqual([12, 14, 17])
    expect(await writeHtml(dark)).toContain('.dk-sheet{background:#0c0e11}')
    expect(strFromU8(unzipSync(await writeDocx(sample()))['word/document.xml']!)).not.toContain('w:background')
  }, 60_000)
})
