import { strFromU8, unzipSync } from 'fflate'
import { describe, expect, it } from 'vitest'
import { writePptx, type DrawnPage, type WritePptxOptions } from '../src/pptx/index'
import { boundsOf, flatten, parsePath, parseTransform, solidParts, at } from '../src/pptx/geometry'
import { fontMetrics, writeFntData } from '../src/pptx/eot'
import { readFntData } from '../src/ream/pptx/embedded-fonts'
import { readPptx } from '../src/ream/pptx/pptx-reader'
import { ttf, withFsType } from './fonts'

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR4nGP4z8DAwMDAwMAAAA4AAf8fGu8AAAAASUVORK5CYII='), char => char.charCodeAt(0))
const PICTURE = `data:image/png;base64,${btoa(String.fromCharCode(...PNG))}`
const page = (body: string, extra: Partial<DrawnPage> = {}): DrawnPage => ({ width: 960, height: 540, svg: `<svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720">${body}</svg>`, ...extra })
async function slides(pages: DrawnPage[], options: WritePptxOptions = {}) {
  const drawn: string[] = []
  const result = await writePptx(pages, { png: svg => { drawn.push(svg); return PNG }, ...options })
  const parts = unzipSync(result.bytes)
  return { ...result, parts, drawn, slide: (n = 1) => strFromU8(parts[`ppt/slides/slide${n}.xml`]!), text: (path: string) => strFromU8(parts[path]!) }
}
const words = (slide: string) => [...slide.matchAll(/<a:p>(.*?)<\/a:p>/g)].map(([, inner]) => [...inner!.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(match => match[1]).join(''))

describe('drawn pages as slides', () => {
  it('writes words as text, shapes as shapes, and a full sheet of colour as the background', async () => {
    const { slide, drawn } = await slides([page('<rect width="1280" height="720" fill="#102030"/><text x="100" y="200" font-family="Roboto" font-size="40" fill="#fff">Fish &amp; <tspan font-weight="700">chips</tspan></text><circle cx="640" cy="360" r="50" fill="red"/><rect x="10" y="20" width="100" height="50" rx="10" fill="#abc" fill-opacity=".5"/>')])
    expect(slide()).toContain('<p:bg><p:bgPr><a:solidFill><a:srgbClr val="102030"/>')
    expect(words(slide())).toEqual(['Fish &amp; chips'])
    expect(slide()).toMatch(/sz="3000" b="1"[^>]*>.*?<a:latin typeface="\+mn-lt"\/>/)
    expect(slide()).toContain('prst="ellipse"')
    expect(slide()).toMatch(/prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 20000"/)
    expect(slide()).toContain('<a:srgbClr val="AABBCC"><a:alpha val="50000"/></a:srgbClr>')
    // 640 − 50 px is 442.5 pt.
    expect(slide()).toContain(`<a:off x="${442.5 * 12700}"`)
    expect(drawn).toEqual([])
  })

  it('keeps a wrapped paragraph in one box, with hard breaks as paragraphs', async () => {
    const { slide } = await slides([page('<text font-family="Roboto" font-size="20" data-wrap-width="300" data-leading="28"><tspan x="40" y="100">One line that</tspan><tspan x="40" y="128" data-wrap="soft">goes on</tspan><tspan x="40" y="170">A new paragraph</tspan></text>')])
    expect(words(slide())).toEqual(['One line that goes on', 'A new paragraph'])
    expect(slide()).toContain('wrap="square"')
    expect(slide()).toContain('<a:spcBef><a:spcPts val="1050"/>') // 42 − 28 px of extra room
  })

  it('makes the heading the slide’s title and chapters the deck’s sections', async () => {
    const { slide, text } = await slides([page('<text x="10" y="50">Colour</text>', { heading: 'Colour', section: 'Colour' }), page('<text x="10" y="50">Contents</text>', { section: 'Type' })])
    expect(slide(1)).toContain('<p:ph type="title"/>')
    expect(slide(2)).not.toContain('type="title"')
    expect(text('ppt/presentation.xml').match(/<p14:section name="(Colour|Type)"/g)).toHaveLength(2)
    expect(text('ppt/slides/_rels/slide1.xml.rels')).toContain('slideLayout2.xml')
  })

  it('names the brand’s colours and faces in the theme', async () => {
    const { slide, text } = await slides([page('<rect width="50" height="50" fill="#AA0011"/><text x="9" y="99" font-family="Head" fill="#111111">Hi</text>')], { theme: { dark: '#111111', light: '#fafafa', accents: ['#aa0011'], headingFont: 'Head', bodyFont: 'Body' } })
    expect(text('ppt/theme/theme1.xml')).toContain('<a:accent1><a:srgbClr val="AA0011"/></a:accent1>')
    expect(slide()).toContain('<a:schemeClr val="accent1"/>')
    expect(slide()).toMatch(/<a:schemeClr val="tx1"\/><\/a:solidFill><a:latin typeface="\+mj-lt"\/>/)
  })

  it('draws only the part a slide cannot, and keeps the words on it editable', async () => {
    const { slide, drawn } = await slides([page('<defs><clipPath id="c"><rect width="100" height="100"/></clipPath></defs><g clip-path="url(#c)" data-name="Pattern"><circle cx="100" cy="50" r="40" fill="#123"/><text x="5" y="50">Over it</text></g><rect x="300" width="20" height="20"/>')])
    expect(drawn).toHaveLength(1)
    expect(drawn[0]).toContain('<clipPath id="c">')
    expect(drawn[0]).not.toContain('Over it')
    expect(words(slide())).toEqual(['Over it'])
    expect(slide().match(/<p:pic>/g)).toHaveLength(1)
    expect(slide()).toContain('asvg:svgBlip')
    expect(slide()).toContain('prst="rect"')
  })

  it('cuts plain boxes and photographs to a clip without a picture of them', async () => {
    const { slide, drawn, parts } = await slides([page(`<defs><clipPath id="c"><rect x="0" y="0" width="100" height="50" rx="8"/></clipPath><clipPath id="d"><rect x="200" y="0" width="100" height="50"/></clipPath></defs><g clip-path="url(#c)"><image href="${PICTURE}" width="100" height="50" preserveAspectRatio="xMidYMid slice"/></g><g clip-path="url(#d)"><rect x="150" width="100" height="100" fill="#444"/></g>`)])
    expect(drawn).toEqual([])
    expect(slide()).toContain('<a:srcRect l="0" t="25000" r="0" b="25000"/>')
    expect(slide()).toMatch(/<a:srcRect[^>]*\/>.*?prst="roundRect"/)
    expect(slide()).toContain(`<a:off x="${150 * 12700}" y="0"/><a:ext cx="${37.5 * 12700}" cy="${37.5 * 12700}"/>`)
    expect(Object.keys(parts).filter(name => name.startsWith('ppt/media/'))).toHaveLength(1)
  })

  it('measures per cent against the drawing it is in', async () => {
    const { slide } = await slides([page('<svg x="100" y="0" width="200" height="100" viewBox="0 0 400 200"><rect width="100%" height="50%" fill="#246"/></svg>')])
    expect(slide()).toContain(`<a:off x="${75 * 12700}" y="0"/><a:ext cx="${150 * 12700}" cy="${37.5 * 12700}"/>`)
  })

  it('groups named artwork, and turns, lines and gradients stay native', async () => {
    const { slide, drawn } = await slides([page('<defs><linearGradient id="g" gradientTransform="rotate(90 .5 .5)"><stop offset="0" stop-color="#000"/><stop offset="1" stop-color="#fff"/></linearGradient></defs><g data-name="Logo"><path d="M0 0H10V10H0Z"/><path d="M20 0h10v10h-10z"/></g><path d="M0 100L100 50" stroke="#000" stroke-width="2" stroke-dasharray="4 2"/><rect x="300" y="300" width="100" height="20" transform="rotate(30 350 310)"/><rect x="500" y="0" width="100" height="100" fill="url(#g)"/>')])
    expect(drawn).toEqual([])
    expect(slide()).toMatch(/<p:grpSp><p:nvGrpSpPr><p:cNvPr id="\d+" name="Logo"/)
    expect(slide()).toMatch(/<p:cxnSp>.*flipV="1".*<a:ds d="200000" sp="100000"\/>/)
    expect(slide()).toContain('rot="1800000"')
    expect(slide()).toMatch(/<a:gradFill.*<a:lin ang="5400000"/)
  })

  it('reads back in the kit’s own reader', async () => {
    const doc = readPptx((await slides([page('<text x="40" y="100">Read me back</text>')])).bytes)
    expect(JSON.stringify(doc.doc)).toContain('Read me back')
  })

  it('embeds the faces a licence allows and names the ones it leaves out', async () => {
    const drawn = page('<text x="9" y="99" font-family="Open">a</text><text x="9" y="199" font-family="Shut">b</text><text x="9" y="299" font-family="Absent">c</text>')
    const { parts, notices, text } = await slides([drawn], { fonts: [{ family: 'Open', bytes: ttf() }, { family: 'Shut', bytes: withFsType(ttf(), 2) }, { family: 'Unused', bytes: ttf('Bold') }] })
    const files = Object.keys(parts).filter(name => name.endsWith('.fntdata'))
    expect(files).toHaveLength(1)
    const face = readFntData(parts[files[0]!]!)
    expect(face.kind === 'font' && face.bytes.length).toBe(ttf().length)
    expect(text('ppt/presentation.xml')).toContain('<p:font typeface="Open"/><p:regular r:id="rId3"/>')
    expect(notices.join('\n')).toMatch(/Shut is not in the file/)
    expect(notices.join('\n')).toMatch(/Absent is not in the file/)
  })

  it('gives the same file for the same pages, and refuses what it cannot write', async () => {
    const pages = [page('<text x="9" y="99">a</text>')]
    expect((await writePptx(pages)).bytes).toEqual((await writePptx(pages)).bytes)
    await expect(writePptx([])).rejects.toThrow(/at least one page/)
    await expect(writePptx([...pages, { ...pages[0]!, width: 500 }])).rejects.toThrow(/one size/)
    await expect(writePptx([page('<image href="https://example.test/a.png" width="9" height="9"/>')])).rejects.toThrow(/carry its own data/)
    await expect(writePptx([page('<g style="mix-blend-mode:multiply"><rect width="9" height="9"/></g>')])).rejects.toThrow(/pass `png`/)
    await expect(writePptx([{ ...pages[0]!, svg: '<!DOCTYPE svg [<!ENTITY a "b">]><svg/>' }])).rejects.toThrow(/document type/)
  })
})

describe('path geometry', () => {
  it('reads every path command, with run-together arc flags', () => {
    const box = boundsOf(flatten(parsePath('m10 10h20v20h-20z M50 50a10 10 0 1110 10 M0 0q5 10 10 0t10 0 M0 0c0 5 5 5 5 0s5-5 5 0')))!
    expect(box.x).toBeCloseTo(0, 5)
    expect(box.y).toBeCloseTo(-5, 1) // the reflected quadratic
    expect(box.x + box.width).toBeCloseTo(70, 0)
    const circle = boundsOf(flatten(parsePath('M0 5A5 5 0 1 1 10 5A5 5 0 1 1 0 5Z')))!
    expect([circle.x, circle.y, circle.width, circle.height].map(value => +value.toFixed(2))).toEqual([0, 0, 10, 10])
  })
  it('starts a new outline where drawing goes on after a close', () => {
    expect(parsePath('M1 2h3v3zl3 3').slice(-3)).toEqual([{ type: 'Z' }, { type: 'M', x: 1, y: 2 }, { type: 'L', x: 4, y: 5 }])
  })
  it('composes transforms in order', () => expect(at(parseTransform('translate(10 20) scale(2) rotate(90)'), 1, 0).map(value => +value.toFixed(6))).toEqual([10, 22]))
  it('keeps a counter as a hole but never makes one where outlines overlap', () => {
    const ring = 'M0 0H10V10H0ZM2 2V8H8V2Z'
    expect(solidParts(parsePath(ring))).toHaveLength(1)
    expect(solidParts(parsePath(`${ring}M5 0H20V10H5Z`))).toHaveLength(2)
    expect(solidParts(parsePath('M0 0H10V10H0ZM5 5H15V15H5Z'))).toHaveLength(2)
  })
})

it('writes a font container the reader opens, and measures the face', () => {
  const face = readFntData(writeFntData(ttf('Bold'), 'Roboto', 'Bold'))
  expect(face.kind).toBe('font')
  const metrics = fontMetrics(ttf())!
  expect(metrics.ascent).toBeGreaterThan(0.8)
  expect(metrics.ascent + metrics.descent).toBeLessThan(1.5)
  expect(fontMetrics(new Uint8Array(20))).toBeNull()
})
