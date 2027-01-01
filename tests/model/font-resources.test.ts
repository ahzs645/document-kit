import { expect, it, vi } from 'vitest'
import { fontCharacters, lazyResource } from '../../src'
import { parseTtf } from '../../src/ream/core/font'
import { shapeGlyphs } from '../../src/ream/core/font/measure'
import { ttf } from '../fonts'

it('maps code points through the layout cmap within the supplied view, once per immutable face', () => {
  const bytes = ttf()
  const data = new Uint8Array(bytes.length + 20)
  data.set(bytes, 12)
  const view = data.subarray(12, 12 + bytes.length)
  const loaded = fontCharacters(view)
  expect(loaded).toBe(fontCharacters(view))
  expect(loaded.has(65)).toBe(true)
  expect(loaded.has(-1)).toBe(false)
  expect(loaded.has(0x110000)).toBe(false)
  expect(loaded.has(0xffff)).toBe(false)
  expect(fontCharacters(data.subarray(12, 120)).has(65)).toBe(false)
  const parsed = parseTtf(view)
  let mismatch = 0
  for (let cp = 0; cp <= 0xffff; ++cp) {
    if (cp !== 0x2011 && loaded.has(cp) !== (parsed.glyphForCodepoint(cp) > 0)) ++mismatch
  }
  expect(mismatch).toBe(0)
  expect(view).toEqual(bytes)
})

it('rejects truncated groups before allocating and handles supplementary characters', () => {
  const data = new Uint8Array(68)
  const view = new DataView(data.buffer)
  view.setUint16(4, 1)
  data.set([99, 109, 97, 112], 12)
  view.setUint32(20, 28)
  view.setUint32(24, 40)
  view.setUint16(30, 1)
  view.setUint16(32, 3)
  view.setUint16(34, 10)
  view.setUint32(36, 12)
  view.setUint16(40, 12)
  view.setUint32(44, 28)
  view.setUint32(52, 1)
  view.setUint32(56, 0x10000)
  view.setUint32(60, 0x10002)
  view.setUint32(64, 42)
  expect(fontCharacters(data).has(0x10001)).toBe(true)
  const broken = data.slice()
  new DataView(broken.buffer).setUint32(52, 0xffffffff)
  expect(fontCharacters(broken).has(0x10001)).toBe(false)
})

it('only accesses pair tables when a caller asks for kerning', () => {
  const font = parseTtf(ttf())
  const read = vi.spyOn(font, 'kerning', 'get')
  expect(shapeGlyphs(font, 'AV').gids.length).toBe(2)
  expect(read).not.toHaveBeenCalled()
  expect(font.kerning).toBe(font.kerning)
})

it('shares pending and completed resources, and can try again after failure', async () => {
  let calls = 0
  const load = lazyResource(async () => {
    if (++calls === 1) throw new Error('offline')
    return 42
  })
  const failed = load()
  expect(load()).toBe(failed)
  await expect(failed).rejects.toThrow('offline')
  const retry = load()
  expect(await retry).toBe(42)
  expect(load()).toBe(retry)
  expect(calls).toBe(2)
})
