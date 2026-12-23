import { describe, expect, it } from 'vitest'
import { writeDocx } from '../../src/docx/index'
import { writeHtml } from '../../src/html/index'
import { document as doc, equation, frame, paragraph, row, section, table } from '../../src/model/index'
import { parseEquation, type Section } from '../../src/model/index'
import { all, readPackage } from './helpers'

const SIEVE = String.raw`y = \frac{x}{1 + x/y_{\infty}}`
const write = async (...blocks: Parameters<typeof section>[0]) => readPackage(await writeDocx(doc([section(blocks)]))).document

describe('equation block', () => {
  it('writes native Word mathematics with its number at the right edge', async () => {
    const xml = await write(equation(SIEVE, { number: '(1)', bookmark: 'eq_sieve' }))
    expect(all(xml, /<m:oMath>/)).toHaveLength(1)
    expect(xml).toMatch(/<m:f>.*<m:num>.*x.*<\/m:num><m:den>.*∞.*<\/m:den><\/m:f>/)
    expect(xml).toContain('w:name="eq_sieve"')
    expect(xml).toMatch(/<w:tab w:val="center"[^>]*\/><w:tab w:val="right"/)
    expect(xml.indexOf('(1)')).toBeGreaterThan(xml.indexOf('</m:oMath>'))
  })

  it('writes scripts, roots, brackets and text', async () => {
    const xml = await write(equation(String.raw`z_a^2 = -\ln\left[\langle e^{-x}\rangle\right] \cdot \sqrt{2} \text{ per unit}`))
    for (const tag of ['m:sSubSup', 'm:sSup', 'm:rad', 'm:d>']) expect(xml).toContain(`<${tag}`)
    expect(xml).toContain('−')
    expect(xml).toContain(' per unit')
  })

  it('writes MathML in the HTML', async () => {
    const html = await writeHtml(doc([section([equation(SIEVE, { number: '(1)' })])]))
    expect(html).toContain('<mfrac><mrow><mi>x</mi></mrow>')
    expect(html).toContain('(1)')
  })

  it('lets a link land on a caption', async () => {
    const captioned = table([row(['1'])], { caption: { text: 'Results', bookmark: 'tab_results' } })
    const linked = paragraph([{ type: 'text', text: 'Table 1', link: '#tab_results' }])
    const xml = await write(linked, captioned)
    expect(xml).toContain('w:name="tab_results"')
    expect(xml).toContain('w:anchor="tab_results"')
    const html = writeHtml(doc([section([linked, captioned])]))
    const id = /<span id="([^"]+)">Table 1/.exec(html)?.[1]
    expect(html).toContain(`href="#${id}"`)
  })

  it('numbers the lines of a section', async () => {
    const xml = async (lineNumbers: NonNullable<Section['lineNumbers']>) =>
      readPackage(await writeDocx(doc([section([equation('x = 1')], { lineNumbers })]))).document
    expect(await xml(true)).toMatch(/<w:lnNumType [^>]*w:countBy="1"[^>]*w:restart="continuous"/)
    expect(await xml({ every: 5, restart: 'page' })).toMatch(/<w:lnNumType [^>]*w:countBy="5"[^>]*w:restart="newPage"/)
    expect(await xml(false)).not.toContain('lnNumType')
  })

  it('is allowed in a frame', async () => {
    await expect(write(frame([equation('x = 1')], { x: 0, y: 0, width: 200 }))).resolves.toContain('<m:oMath>')
  })

  it.each([
    [String.raw`\iint x`, String.raw`\iint is not supported`],
    [String.raw`\frac{1`, '"}" is missing'],
    ['(1 + x', '")" is missing'],
    ['x^1^2', 'two "^"'],
    [String.raw`\left( x \right]`, 'is closed by ]'],
    ['  ', 'it is empty'],
  ])('refuses %s by name', (latex, message) => {
    expect(() => parseEquation(latex)).toThrow(message)
  })
})
