import { describe, expect, it } from 'vitest'
import { createDiagramRegistry, graphKitAdapter } from '../../src/diagrams'
import { writeDocx } from '../../src/docx'
import { writeHtml } from '../../src/html'
import { document, figure, figureGrid, image, paragraph, section, type Block, type ImageData } from '../../src/model'
import { compileRecipe, renderRecipeWithCharts, sharedLibrary } from '../../src/recipe'
import { makePng, readPackage } from '../docx/helpers'
import type { ShapeItem } from '../../src/ream/layout/page-doc'
import { layOut } from '../layout/engine'
import { recipe } from '../recipe/helpers'

/** Stands in for GraphKit: a square at the printed width, with that width on the root element, as GraphKit writes it. */
const draw = (source: unknown) => {
  const mm = (source as { publication?: { widthMm?: number } }).publication?.widthMm
  const size = mm === undefined ? 'width="300" height="300"' : `width="600" height="600" data-width-mm="${mm}" data-height-mm="${mm}"`
  return `<svg xmlns="http://www.w3.org/2000/svg" ${size} viewBox="0 0 300 300"><path d="M0 300L300 0" stroke="#000"/></svg>`
}
const widths: number[] = []
const raster = (_svg: string, width: number) => {
  widths.push(width)
  return makePng(8, 8)
}
const registry = createDiagramRegistry([graphKitAdapter(draw)], raster)
const chart = (publication?: Record<string, unknown>) => ({ renderer: 'graph-kit', source: { kind: 'xy', ...(publication ? { publication } : {}) } })
const EMU_PER_MM = 36000

const wordSizes = async (blocks: Block[]) =>
  [...readPackage(await writeDocx(document([section(blocks)]))).document.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => [
    Number(m[1]) / EMU_PER_MM,
    Number(m[2]) / EMU_PER_MM,
  ])
const htmlSizes = (blocks: Block[]) =>
  [...writeHtml(document([section(blocks)])).matchAll(/<img [^>]*width:([\d.]+)pt;height:([\d.]+)pt/g)].map((m) => [
    (Number(m[1]) * 25.4) / 72,
    (Number(m[2]) * 25.4) / 72,
  ])
/** Word takes whole pixels, a quarter of a millimetre. */
const near = (sizes: number[][], width: number, height = width) => {
  expect(sizes).not.toHaveLength(0)
  for (const [w, h] of sizes) {
    expect(Math.abs(w! - width)).toBeLessThan(0.27)
    expect(Math.abs(h! - height)).toBeLessThan(0.27)
  }
}
const both = async (blocks: Block[], width: number) => {
  near(await wordSizes(blocks), width)
  near(htmlSizes(blocks), width)
}

describe('charts drawn for print', () => {
  it('prints a chart at its own width in Word and HTML, whatever the fit box says', async () => {
    const image = (await registry.figure(chart({ widthMm: 90 }))).image!
    expect(image.printWidth).toBeCloseTo((90 / 25.4) * 72, 6)
    await both([figure(image)], 90)
    await both([figure(image, { fit: { width: 400, height: 100, upscale: true }, caption: { text: 'Pairs' } })], 90)
    await both([figure(image, { fit: 'page' })], 90)
  })

  it('takes the width from the spec when the drawing states none', async () => {
    const plain = createDiagramRegistry([graphKitAdapter(() => '<svg width="200" height="100" viewBox="0 0 200 100"/>')], raster)
    const { image } = await plain.figure(chart({ widthMm: 84.6 }))
    near(await wordSizes([figure(image)]), 84.6, 42.3)
  })

  it('shrinks in proportion where the text column is narrower, and never enlarges', async () => {
    const wide = (await registry.figure(chart({ widthMm: 190 }))).image!
    const [[width, height]] = (await wordSizes([figure(wide)])) as [[number, number]]
    expect(width).toBeLessThan(170)
    expect(width).toBeCloseTo(height, 1)
    const small = (await registry.figure(chart({ widthMm: 40 }))).image!
    await both([figureGrid([{ image: small }, { image: small }], 2, { upscale: true })], 40)
  })

  it('is laid out for the PDF at the same size, as vectors', async () => {
    const image = (await registry.figure(chart({ widthMm: 90 }))).image!
    const page = layOut(await writeDocx(document([section([figure(image)])]))).pages[0]!
    expect(page.commands.some((command) => command.type === 'image')).toBe(false)
    const shape = page.commands.find((command): command is ShapeItem => command.type === 'shape')!
    // The square's diagonal, in points, on a page where a point is a point.
    const [move, line] = shape.shape.paths[0]!.segments as Array<{ x: number; y: number }>
    expect(Math.abs(line!.x - move!.x)).toBeCloseTo((90 / 25.4) * 72, 0)
    expect(Math.abs(line!.y - move!.y)).toBeCloseTo((90 / 25.4) * 72, 0)
  })

  it('fits a printed chart into the box of a picture in a line, and leaves other pictures as stated', async () => {
    const printed = (await registry.figure(chart({ widthMm: 90 }))).image!
    const line = (picture: ImageData): Block => paragraph([{ type: 'image', image: picture, width: 90, height: 40 }])
    await both([line(printed)], (40 * 25.4) / 72)
    near(htmlSizes([line(image(makePng(8, 8)))]), (90 * 25.4) / 72, (40 * 25.4) / 72)
  })

  it('rasterizes at 300 dots per inch or more at the printed width', async () => {
    widths.length = 0
    await registry.image(chart({ widthMm: 255 }))
    await registry.image(chart({ widthMm: 90 }), 200)
    await registry.image(chart(), 200)
    expect(widths).toEqual([3012, 1063, 200])
  })

  it('lays a house style under each chart, setting by setting', async () => {
    const drawn: unknown[] = []
    const house = createDiagramRegistry([
      graphKitAdapter((source) => (drawn.push(source), draw(source)), { publication: { preset: 'journal', widthMm: 90 } }),
    ], raster)
    expect((await house.figure(chart())).image!.printWidth).toBeCloseTo((90 / 25.4) * 72, 6)
    await house.figure(chart({ widthMm: 190, aspect: { mode: 'equal' } }))
    expect(drawn).toEqual([
      { kind: 'xy', publication: { preset: 'journal', widthMm: 90 } },
      { kind: 'xy', publication: { preset: 'journal', widthMm: 190, aspect: { mode: 'equal' } } },
    ])
  })

  it('carries the settings through a recipe', async () => {
    const compiled = compileRecipe(recipe('review', [{ use: 'figure', with: { image: { chart: '{{ plot }}' }, caption: 'Pairs' } }]), sharedLibrary())
    const { document: made } = await renderRecipeWithCharts(compiled, { plot: { kind: 'xy', publication: { widthMm: 120 } } }, registry)
    near([...readPackage(await writeDocx(made)).document.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => [Number(m[1]) / EMU_PER_MM, Number(m[2]) / EMU_PER_MM]), 120)
  })

  it('leaves a chart without print settings as it was, and refuses a width that is none', async () => {
    expect((await registry.figure(chart())).image).not.toHaveProperty('printWidth')
    expect(() => writeHtml(document([section([figure({ bytes: makePng(8, 8), printWidth: 0 })])]))).toThrow(/printWidth/)
  })
})
