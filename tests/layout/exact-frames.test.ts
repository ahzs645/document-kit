// A frame of an exact height cuts off what runs past its foot (docs/ream-upstream.md, change 32), and nothing else
// changes. Made-up text throughout.
import { describe, expect, it } from 'vitest'

import { document, frame, paragraph, section, type Block, type FrameBlock } from '../../src/model'
import { writeDocx } from '../../src/docx'
import { createFontProvider, layoutDocx } from '../../src/layout'
import { layOut, linesOf } from './engine'
import { pageDrawings } from './pdf'
import { diskLoader } from './sample'

const fonts = createFontProvider(diskLoader)
const page = { paper: 'letter' as const, margins: { top: 72, bottom: 72, left: 72, right: 72, header: 36, footer: 36 } }
const docxOf = (blocks: Block[]) => writeDocx(document([section(blocks, { page })]))
const tight = { spacing: { before: 0, after: 0, line: { exact: 14 } }, text: { font: 'Arial', size: 10 } }
const lines = (n: number) => Array.from({ length: n }, (_, i) => paragraph(`Framed line ${i + 1}.`, tight))
const framed = (n: number, height: number, heightRule: NonNullable<FrameBlock['heightRule']>) =>
  frame(lines(n), { x: 300, y: 400, width: 200, height }, { wrap: 'none', heightRule })
const itemsOf = async (block: Block) => layOut(await docxOf([paragraph('Flow.'), block])).pages[0]!
const framedLines = (laid: Awaited<ReturnType<typeof itemsOf>>) => linesOf(laid).filter((l) => l.text.startsWith('Framed')).map((l) => l.text)

describe('a frame of an exact height', () => {
  it('is seen through a window that ends at its foot when its text is longer', async () => {
    const laid = await itemsOf(framed(5, 35, 'exact'))
    // 35 pt holds two lines and half of the third; the fourth and fifth are wholly below.
    expect(framedLines(laid)).toEqual(['Framed line 1.', 'Framed line 2.', 'Framed line 3.'])
    const windows = laid.commands.flatMap((c) => (c.window ? [c.window] : []))
    expect(windows).toHaveLength(3)
    for (const w of windows) {
      expect(w.y + w.height).toBeCloseTo(435, 5)
      expect(w.x).toBeLessThanOrEqual(300)
      expect(w.x + w.width).toBeGreaterThanOrEqual(500)
    }
  })

  it('leaves out the lines below its foot in the PDF and the page pictures, and clips the one across it', async () => {
    const laid = await layoutDocx(await docxOf([framed(5, 35, 'exact')]), { fonts })
    expect(laid.pageLines[0]!.map((l) => l.text).filter(Boolean)).toEqual(['Framed line 1.', 'Framed line 2.', 'Framed line 3.'])
    expect(pageDrawings(laid.toPdf().bytes)[0]).toMatch(/ re\s+W\*? n/)
    expect(laid.toPages().pages[0]).toContain('clip-path')
  })

  it('cuts the second line of an answer that wraps in a one-line box', async () => {
    const answer = frame(
      [paragraph('Framed answer that is much too long for a box as narrow as this one is.', { spacing: { before: 0, after: 0, line: { exact: 12 } }, text: { font: 'Arial', size: 9 } })],
      { x: 300, y: 400, width: 120, height: 12 },
      { wrap: 'none', heightRule: 'exact' },
    )
    expect(framedLines(await itemsOf(answer))).toHaveLength(1)
  })
})

describe('a word wider than an exact frame', () => {
  const word = (height: number) =>
    frame([paragraph('Framed', { spacing: { before: 0, after: 0, line: { exact: 12 } }, text: { font: 'Arial', size: 9 } })], { x: 300, y: 400, width: 20, height }, { wrap: 'none', heightRule: 'exact' })

  it('is cut at the side of a box with room for one line', async () => {
    const [item] = (await itemsOf(word(12))).commands.filter((c) => c.window !== undefined)
    expect(item!.window!.x + item!.window!.width).toBeCloseTo(320, 5)
  })

  it('runs on in a taller box, where Word shows the rest of it on the next line', async () => {
    expect((await itemsOf(word(40))).commands.some((c) => c.window !== undefined)).toBe(false)
  })
})

describe('what it leaves alone', () => {
  it.each([
    ['an exact frame whose text fits', () => framed(2, 35, 'exact'), 2],
    ['a frame that grows with its text', () => framed(5, 35, 'atLeast'), 5],
    ['a frame without a height', () => frame(lines(5), { x: 300, y: 400, width: 200 }, { wrap: 'none' }), 5],
  ])('%s has all its lines and no window', async (_, block, count) => {
    const laid = await itemsOf(block())
    expect(framedLines(laid)).toHaveLength(count)
    expect(laid.commands.some((c) => c.window !== undefined)).toBe(false)
  })
})
