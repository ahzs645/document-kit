/**
 * Browser case: a drawn page written as an editable slide by the built `document-kit/pptx`, with a font embedded and
 * the one part a slide cannot clip drawn as PNG by the page's own canvas. Made-up content only.
 */
import { writePptx } from 'document-kit/pptx'
import { strFromU8, unzipSync } from 'fflate'

function check(ok, message) {
  if (!ok) throw new Error(message)
}

async function png(svg, width) {
  const image = new Image()
  image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`
  await image.decode()
  const canvas = document.createElement('canvas')
  canvas.width = width
  canvas.height = Math.max(1, Math.round((width * image.naturalHeight) / image.naturalWidth))
  canvas.getContext('2d').drawImage(image, 0, 0, canvas.width, canvas.height)
  return new Uint8Array(await (await new Promise((done) => canvas.toBlob(done, 'image/png'))).arrayBuffer())
}

export default async function run({ loadFont }) {
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720"><defs><clipPath id="c"><circle cx="900" cy="300" r="100"/></clipPath></defs><rect width="1280" height="720" fill="#f4f1ea"/><text x="80" y="140" font-family="Arimo" font-size="48">A drawn page</text><g clip-path="url(#c)"><rect x="800" y="200" width="200" height="200" fill="#1f4e46"/></g></svg>'
  const { bytes, notices, fonts } = await writePptx([{ title: 'One', heading: 'A drawn page', width: 960, height: 540, svg }], { title: 'Browser deck', fonts: [{ family: 'Arimo', bytes: await loadFont('Arimo-Regular.ttf') }], png })
  const parts = unzipSync(bytes)
  const slide = strFromU8(parts['ppt/slides/slide1.xml'])
  check(slide.includes('<a:t>A drawn page</a:t>') && slide.includes('type="title"'), 'the words are not an editable title')
  check((slide.match(/<p:pic>/g) ?? []).length === 1, 'the clipped part is not one picture')
  check(notices.length === 0 && fonts[0]?.embedded && parts['ppt/fonts/font1.fntdata'], `the font is not embedded: ${notices}`)
  return { bytes: bytes.length, parts: Object.keys(parts).length }
}
