/**
 * A TrueType font in the container a presentation embeds it in: Embedded OpenType (`.fntdata`), stored plainly.
 * The layout is the one `src/ream/pptx/embedded-fonts.ts` reads.
 */
interface Table { offset: number; length: number }

function tables(view: DataView): Map<string, Table> {
  const out = new Map<string, Table>()
  for (let i = 0, count = view.getUint16(4); i < count; i++) {
    const at = 12 + i * 16
    out.set(String.fromCharCode(view.getUint8(at), view.getUint8(at + 1), view.getUint8(at + 2), view.getUint8(at + 3)), { offset: view.getUint32(at + 8), length: view.getUint32(at + 12) })
  }
  return out
}
const viewOf = (bytes: Uint8Array) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)

export interface FontMetrics { ascent: number; descent: number }

/** How far a face reaches above and below its baseline, for text one unit high; null when it cannot be read. */
export function fontMetrics(bytes: Uint8Array): FontMetrics | null {
  try {
    const view = viewOf(bytes)
    const found = tables(view)
    const [head, hhea, os2] = [found.get('head'), found.get('hhea'), found.get('OS/2')]
    if (!head || !hhea) return null
    const unit = view.getUint16(head.offset + 18)
    const [ascent, descent, gap] = [view.getInt16(hhea.offset + 4), -view.getInt16(hhea.offset + 6), view.getInt16(hhea.offset + 8)]
    if (!unit) return null
    if (ascent + descent > 0) return { ascent: ascent / unit, descent: (descent + Math.max(0, gap)) / unit }
    return os2 && os2.length >= 78 ? { ascent: view.getUint16(os2.offset + 74) / unit, descent: view.getUint16(os2.offset + 76) / unit } : null
  } catch { return null }
}

export function writeFntData(font: Uint8Array, family: string, style: string): Uint8Array {
  const view = viewOf(font)
  const found = tables(view)
  const os2 = found.get('OS/2')
  const head = found.get('head')
  if (!os2 || !head) throw new Error(`document-kit: ${family} has no OS/2 or head table, so it cannot be embedded`)
  const names = [family, style, '', `${family} ${style}`.trim()]
  const size = 82 + names.reduce((sum, name) => sum + 2 + name.length * 2 + 2, 0) + 2 + font.length
  const out = new Uint8Array(size)
  const to = viewOf(out)
  to.setUint32(0, size, true)
  to.setUint32(4, font.length, true)
  to.setUint32(8, 0x00020001, true)
  out.set(font.subarray(os2.offset + 32, os2.offset + 42), 16) // PANOSE
  out[26] = 1 // the default character set
  out[27] = view.getUint16(os2.offset + 62) & 1
  to.setUint32(28, view.getUint16(os2.offset + 4), true)
  to.setUint16(32, view.getUint16(os2.offset + 8), true)
  to.setUint16(34, 0x504c, true)
  for (let i = 0; i < 4; i++) to.setUint32(36 + i * 4, view.getUint32(os2.offset + 42 + i * 4), true)
  if (os2.length >= 86) for (let i = 0; i < 2; i++) to.setUint32(52 + i * 4, view.getUint32(os2.offset + 78 + i * 4), true)
  to.setUint32(60, view.getUint32(head.offset + 8), true)
  let at = 82
  for (const name of names) {
    to.setUint16(at, name.length * 2, true); at += 2
    for (let i = 0; i < name.length; i++, at += 2) to.setUint16(at, name.charCodeAt(i), true)
    at += 2
  }
  out.set(font, at + 2) // after an empty root string
  return out
}
