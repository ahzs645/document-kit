import { strFromU8, unzipSync } from 'fflate'
import { describe, expect, it } from 'vitest'
import { bold, checkbox, document, heading, list, paragraph, section } from '../src/index'
import { writeMarkdown, writeSlides } from '../src/guides/index'
import { writeHtml, writeHtmlFragments } from '../src/html/index'

const sample = document([section([
  heading(1, 'Example <guide>'), heading(2, 'Start here'), heading(3, '1. Read this'),
  paragraph('# This stays text\n1. This is not a list'),
  paragraph('Long guidance. '.repeat(160) + 'Last sentence.'),
  list([{ content: [checkbox(true), bold('Check me'), ' safely <tag>'], items: ['A reply'] }]),
])], { metadata: { title: 'Example guide', author: 'Example author' } })

describe('reading guides', () => {
  it('writes headings and escapes literal Markdown', () => {
    const markdown = writeMarkdown(sample)
    expect(markdown).toContain('# Example \\<guide\\>')
    expect(markdown).toContain('### 1. Read this')
    expect(markdown).toContain('\\# This stays text\n1\\. This is not a list')
    expect(markdown).toContain('- [x] **Check me** safely \\<tag\\>\n  - A reply')
  })

  it('writes continuation slides and preserves the final sentence as editable text', async () => {
    const parts = unzipSync(await writeSlides(sample))
    const slides = Object.keys(parts).filter(name => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    expect(slides.length).toBeGreaterThan(4)
    expect(slides.map(name => strFromU8(parts[name]!)).join('')).toContain('Last sentence.')
    expect(strFromU8(parts['docProps/core.xml']!)).toContain('Example author')
  })

  it('opts into responsive screen layout and an offline policy', () => {
    expect(writeHtml(sample)).not.toContain('Content-Security-Policy')
    const html = writeHtml(sample, { responsive: true, offline: true })
    expect(html).toContain('Content-Security-Policy')
    expect(html).toContain('@media screen and (max-width:900px)')
    expect(html).toContain('@page dk-s0')
  })

  it('renders reusable HTML fragments without adding a page shell', () => {
    const { bodies, css } = writeHtmlFragments(document([section([heading(3, 'First <step>')]), section([heading(3, 'Final step')])]))
    expect(bodies).toHaveLength(2)
    expect(bodies[0]).toContain('First &lt;step&gt;')
    expect(bodies[1]).toContain('Final step')
    expect(bodies.join('')).not.toContain('<html')
    expect(css).toContain('.dk-ps-Heading3')
  })
})

describe('decision guides', () => {
  const guide = document([section([
    heading(2, 'Select a format'),
    { type: 'table', rows: [
      { role: 'header', cells: ['Choice', 'Result'] },
      { cells: ['A | B', { content: 'One copy' }] },
      { cells: [null, 'Two copies'] },
    ] },
    { type: 'paragraph', disclosure: 'What if <empty>?', content: 'Select the first row.' },
    paragraph({ type: 'text', text: 'Related guide', link: 'https://example.org/a(b)' }),
  ])])

  it('keeps tables and escapes disclosure text without scripting', () => {
    const html = writeHtml(guide, { offline: true })
    expect(html).toContain('<summary>What if &lt;empty&gt;?</summary>')
    expect(html).toContain('<table')
    const paths = writeHtml(document([section(['/help#step', '//other', '/\\other', 'javascript:alert(1)']
      .map(link => paragraph({ type: 'text', text: 'Guide', link })))]))
    expect(paths).toContain('href="/help#step"')
    expect(paths).not.toContain('href="//')
    expect(paths).not.toContain('href="/\\')
    expect(paths).not.toContain('javascript:')
    expect(html).not.toContain('<script')
    const md = writeMarkdown(guide)
    expect(md).toContain('| Choice | Result |\n| --- | --- |\n| A \\| B | One copy |')
    expect(md).toContain('**What if \\<empty\\>?**')
    expect(md).toContain('[Related guide](https://example.org/a%28b%29)')
  })

  it('keeps editable cells and expanded answers in slides', async () => {
    const parts = unzipSync(await writeSlides(guide))
    const xml = Object.entries(parts).filter(([name]) => /^ppt\/slides\/slide\d+.xml$/.test(name))
      .map(([, part]) => strFromU8(part)).join('')
    expect(xml).toContain('<a:tbl>')
    expect(xml.replace(/<[^>]*>/g, '')).toContain('Two copies')
    expect(xml).toContain('Select the first row.')
  })

  it('refuses to misalign spanned cells', () => {
    expect(() => writeMarkdown(document([section([{ type: 'table', rows: [
      { cells: [{ content: 'combined', colSpan: 2 }] },
    ] }])]))).toThrow(/merged/)
  })
})
