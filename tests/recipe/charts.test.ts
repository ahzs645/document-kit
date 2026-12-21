import { expect, it } from 'vitest'
import { createDiagramRegistry, graphKitAdapter } from '../../src/diagrams'
import { writeDocx } from '../../src/docx'
import { writeHtml } from '../../src/html'
import { compileRecipe, renderRecipe, renderRecipeWithCharts, checkRecipe, sharedLibrary, type Json } from '../../src/recipe'
import { makePng, readPackage } from '../docx/helpers'
import { comp, lib, recipe } from './helpers'

const build = (blocks: Json[]) => compileRecipe(recipe('review', [{ use: 'plots' }]), lib([comp('plots', blocks)]))
const chart = { type: 'figure', image: { chart: '{{ plot }}' }, caption: 'Readings', alt: 'Trend' }
const png = makePng(48, 28)
const adapter = graphKitAdapter(() => '<svg/>')

it('renders literal and bound chart specs only in active branches and prints real pictures', async () => {
  const compiled = build([
    { for: 'item in items', do: [{ ...chart, image: { chart: { title: '{{ item.name }}', series: '{{ item.data }}' }, pixelWidth: 720 } }] },
    { if: 'skip', then: [chart] },
    { type: 'paragraph', content: [{ type: 'image', image: chart.image, width: 90, height: 40 }] },
  ])
  const requests: unknown[] = []
  const widths: number[] = []
  const registry = createDiagramRegistry([graphKitAdapter(source => {
    requests.push(source)
    return '<svg xmlns="http://www.w3.org/2000/svg" width="48" height="28"><circle cx="8" cy="8" r="3"/></svg>'
  })], (svg, width) => {
    expect(svg).toContain('<circle')
    widths.push(width)
    return png
  })
  const data = { items: [{ name: 'West', data: [1, 2] }, { name: 'East', data: [2, 4] }], skip: false, plot: { a: 2 } }
  expect(checkRecipe(compiled, data)).toEqual([])
  const result = await renderRecipeWithCharts(JSON.parse(JSON.stringify(compiled)), data, registry)
  expect(requests).toEqual([{ title: 'West', series: [1, 2] }, { title: 'East', series: [2, 4] }, data.plot])
  expect(widths).toEqual([720, 720, 2400])
  expect(result.toComplete).toEqual([])
  expect(readPackage(await writeDocx(result.document)).document.match(/<w:drawing>/g)).toHaveLength(3)
  expect(readPackage(await writeDocx(result.document)).document.match(/asvg:svgBlip/g)).toHaveLength(3)
  expect(writeHtml(result.document)).toContain('svg')
})

it('keeps the sync route and missing-picture rules, and reuses a supplied exact raster', () => {
  const compiled = build([{ ...chart, image: { chart: '{{ plot }}', cachedImage: '{{ png }}' } }])
  expect(renderRecipe(compiled, { plot: {}, png }).document.sections[0]!.body[0]).toMatchObject({ image: { bytes: png } })
  expect(renderRecipe(compiled, {}).document.sections[0]!.body[0]).toMatchObject({ image: null })
  expect(() => renderRecipe(compiled, { plot: {} })).toThrow(/renderRecipeWithCharts/)
})

it('does not silently export a blank when a chart or its renderer fails', async () => {
  expect(() => build([{ ...chart, image: { chart: {}, typo: 42 } }])).toThrow(/typo/)
  expect(() => renderRecipe(build([{ ...chart, image: { chart: {}, pixelWidth: -1 } }]), {})).toThrow(/pixelWidth/)
  const compiled = build([chart])
  for (const registry of [createDiagramRegistry([]), createDiagramRegistry([adapter]), createDiagramRegistry([adapter], () => new Uint8Array())]) {
    await expect(renderRecipeWithCharts(compiled, { plot: {} }, registry)).rejects.toMatchObject({ code: 'bad-value', path: expect.stringContaining('image') })
  }
})

it('accepts a chart at the shared figure component boundary without interpreting user text as tags', async () => {
  const compiled = compileRecipe(recipe('review', [{ use: 'figure', with: { image: { chart: '{{ plot }}' } } }]), sharedLibrary())
  const registry = createDiagramRegistry([graphKitAdapter(source => {
    expect(source).toEqual({ title: '{{ untouched }}' })
    return '<svg/>'
  })], () => png)
  const result = await renderRecipeWithCharts(compiled, { plot: { title: '{{ untouched }}' } }, registry)
  expect(result.document.sections[0]!.body[0]).toMatchObject({ type: 'figure', image: { bytes: png, svg: '<svg/>' } })
})
