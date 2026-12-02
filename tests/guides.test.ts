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
