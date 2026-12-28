import { expect, it } from 'vitest'
import { themeXml } from '../src/xlsx/theme'
import { customXml } from '../src/docx/package'
import { xmlText, xmlValue } from '../src/xml'

it('escapes text, and quotes too in a value', () => {
  expect(xmlText('A & B <"c">')).toBe('A &amp; B &lt;"c"&gt;')
  expect(xmlValue('A & B <"c">')).toBe('A &amp; B &lt;&quot;c&quot;&gt;')
})

it('leaves out what XML cannot hold, and keeps line breaks and pictures', () => {
  expect(xmlValue('Block\u000b 12\u0000\n🌲\ud83c')).toBe('Block 12\n🌲')
})

it('keeps a control character out of every part that takes a name', () => {
  // Word marks a line break in a pasted heading with U+000B; Office refuses a file holding one.
  expect(customXml({ 'Prepared\u000bfor': 'North\u000bBlock' })).toContain('NorthBlock')
  expect(customXml({ Project: 'North\u000bBlock' })).not.toMatch(/\u000b/)
  expect(themeXml({ name: 'House\u0001 style' })).not.toMatch(/\u0001/)
})
