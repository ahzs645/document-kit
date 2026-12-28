/**
 * Editable PowerPoint from drawn pages. A page is an SVG with live `<text>`; its words become text boxes, its shapes
 * PowerPoint shapes, and only what a slide cannot draw becomes a picture. Colours and typefaces go in the theme, so
 * the deck can be restyled, and the fonts the licence allows are embedded.
 */
import { strToU8, zipSync, type Zippable } from 'fflate'
import { fontEmbeddingReport, type FontEmbedding, type NamedFont } from '../model/fonts'
import { fontMetrics, writeFntData, type FontMetrics } from './eot'
import { parseColour, readScene, type Item, type Paint, type PictureItem, type Run, type Scene } from './scene'
import { colourXml, emu, runProperties, slideShapes, textFrame, type SlideContext } from './slide'
import { xmlValue } from '../xml'

export interface DrawnPage {
  /** The slide's name, and the section heading PowerPoint lists it under. */
  title?: string
  section?: string
  /** Words drawn on the page that are its title: that text box becomes the slide's title. */
  heading?: string
  /** Page size in points. Every page of a deck has the same size. */
  width: number
  height: number
  svg: string
}

export interface PptxTheme {
  name?: string
  /** Families as the pages name them. */
  headingFont?: string
  bodyFont?: string
  /** Two dark and light pairs, then up to six accents, as hex. Used wherever a page draws exactly that colour. */
  dark?: string
  light?: string
  dark2?: string
  light2?: string
  accents?: readonly string[]
}

export interface WritePptxOptions {
  title?: string
  author?: string
  subject?: string
  theme?: PptxTheme
  /** The faces the pages use. Those whose licence allows it are embedded; all are used to place text exactly. */
  fonts?: readonly NamedFont[]
  /** Draws an SVG `width` pixels wide as PNG. Needed only when a page has a part that must be a picture. */
  png?: (svg: string, width: number) => Uint8Array | Promise<Uint8Array>
}

export interface PptxResult {
  bytes: Uint8Array
  /** What was not carried over as drawn, in plain words. */
  notices: string[]
  fonts: FontEmbedding[]
}

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const TYPE = 'application/vnd.openxmlformats-officedocument.presentationml'
const TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
const DEFAULT_ACCENTS = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47']
const FALLBACK: FontMetrics = { ascent: 0.93, descent: 0.25 }

const relationships = (list: ReadonlyArray<readonly [id: string, type: string, target: string]>) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`
const hexOf = (value: string | undefined, fallback: string) => parseColour(value)?.hex ?? fallback

function themeXml(name: string, colours: Record<string, string>, heading: string, body: string): string {
  const font = (tag: string, face: string) => `<a:${tag}><a:latin typeface="${xmlValue(face)}"/><a:ea typeface=""/><a:cs typeface=""/></a:${tag}>`
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
  return `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${xmlValue(name)}"><a:themeElements><a:clrScheme name="${xmlValue(name)}">${Object.entries(colours).map(([key, hex]) => `<a:${key}><a:srgbClr val="${hex}"/></a:${key}>`).join('')}</a:clrScheme><a:fontScheme name="${xmlValue(name)}">${font('majorFont', heading)}${font('minorFont', body)}</a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${solid.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${[6350, 12700, 19050].map(w => `<a:ln w="${w}">${solid}<a:prstDash val="solid"/></a:ln>`).join('')}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${solid.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`
}

/** The commonest entry of a list, the first one on a tie. */
function commonest<T>(list: readonly T[], key: (entry: T) => string): T | undefined {
  const counts = new Map<string, { entry: T; count: number }>()
  for (const entry of list) { const id = key(entry); const found = counts.get(id); if (found) found.count += 1; else counts.set(id, { entry, count: 1 }) }
  return [...counts.values()].sort((a, b) => b.count - a.count)[0]?.entry
}

export async function writePptx(pages: readonly DrawnPage[], options: WritePptxOptions = {}): Promise<PptxResult> {
  const [firstPage] = pages
  if (!firstPage) throw new Error('document-kit: a presentation needs at least one page')
  const { width, height } = firstPage
  if (pages.some(page => Math.abs(page.width - width) > 0.01 || Math.abs(page.height - height) > 0.01)) throw new Error('document-kit: PowerPoint gives every slide one size; write pages of different sizes as separate presentations')
  if (![width, height].every(side => side >= 72 && side <= 4032)) throw new Error('document-kit: a slide side must be 1 to 56 inches (72 to 4032 points)')

  const scenes = pages.map((page): Scene => readScene(page.svg, width, height))
  const runs: Run[] = []
  const eachRun = (items: readonly Item[]) => { for (const item of items) if (item.type === 'text') for (const paragraph of item.paragraphs) runs.push(...paragraph.runs) }
  for (const scene of scenes) eachRun(scene.items)
  const notices: string[] = []

  // The theme: names for the brand's colours and faces.
  const theme = options.theme ?? {}
  const bodyFont = theme.bodyFont ?? commonest(runs, run => run.family)?.family ?? 'Arial'
  const headingFont = theme.headingFont ?? bodyFont
  const accents = [...(theme.accents ?? []).map(value => hexOf(value, '')).filter(Boolean), ...DEFAULT_ACCENTS].slice(0, 6)
  const palette: Record<string, string> = { dk1: hexOf(theme.dark, '000000'), lt1: hexOf(theme.light, 'FFFFFF'), dk2: hexOf(theme.dark2 ?? theme.dark, '000000'), lt2: hexOf(theme.light2 ?? theme.light, 'FFFFFF') }
  accents.forEach((hex, index) => { palette[`accent${index + 1}`] = hex })
  palette.hlink = accents[0]!
  palette.folHlink = accents[1]!
  const colours = new Map<string, string>()
  const given = Math.min(6, theme.accents?.length ?? 0)
  const roles: Array<[string, string]> = [['tx1', 'dk1'], ['bg1', 'lt1'], ['tx2', 'dk2'], ['bg2', 'lt2'], ...Array.from({ length: given }, (_, i): [string, string] => [`accent${i + 1}`, `accent${i + 1}`])]
  if (options.theme) for (const [name, slot] of roles) if (!colours.has(palette[slot]!)) colours.set(palette[slot]!, name)
  const families = new Map([[headingFont.toLowerCase(), '+mj-lt'], [bodyFont.toLowerCase(), '+mn-lt']])

  // The faces: measured to place lines, embedded where the licence lets them be.
  const faces = (options.fonts ?? []).map(font => ({ ...font, bytes: font.bytes instanceof Uint8Array ? font.bytes : new Uint8Array(font.bytes) }))
  const faceKey = (family: string, bold: boolean, italic: boolean) => `${family.trim().toLowerCase()}|${bold}|${italic}`
  const measured = new Map<string, FontMetrics>()
  for (const face of faces) { const found = fontMetrics(face.bytes); if (found) measured.set(faceKey(face.family, (face.weight ?? 400) >= 600, face.style === 'italic'), found) }
  const metrics = (run: Run) => measured.get(faceKey(run.family, run.bold, run.italic)) ?? measured.get(faceKey(run.family, false, false)) ?? FALLBACK
  const used = new Set(runs.map(run => run.family.toLowerCase()))
  for (const family of [headingFont, bodyFont]) used.add(family.toLowerCase())
  const wanted = faces.filter(face => used.has(face.family.trim().toLowerCase()))
  const report = fontEmbeddingReport(wanted, 'docx')

  const parts: Zippable = {}
  const put = (path: string, content: string) => { parts[path] = strToU8(content) }
  const overrides: Array<[string, string]> = []
  const media = new Map<string, string>()
  const store = (bytes: Uint8Array, extension: string) => {
    let hash = 0x811c9dc5
    for (const byte of bytes) hash = Math.imul(hash ^ byte, 0x01000193) >>> 0
    let key = `${hash}-${bytes.length}-${extension}`
    for (;;) {
      const known = media.get(key)
      if (!known) break
      const other = (parts[`ppt/media/${known}`] as [Uint8Array, unknown])[0]
      if (other.every((byte, index) => byte === bytes[index])) return known
      key += '+'
    }
    const name = `image${media.size + 1}.${extension}`
    media.set(key, name)
    parts[`ppt/media/${name}`] = [bytes, { level: extension === 'svg' ? 6 : 0 }]
    return name
  }

  // Pictures of what a slide cannot draw, made once for each different one.
  const drawings = new Map<string, Uint8Array>()
  const vectors = scenes.flatMap(scene => scene.items.flatMap(item => (item.type === 'group' ? item.items : [item]))).filter((item): item is PictureItem & { source: { svg: string } } => item.type === 'picture' && 'svg' in item.source)
  if (vectors.length && !options.png) throw new Error('document-kit: part of a page can only be a picture on a slide (a clip, mask, filter or blend); pass `png` to draw it')
  for (const item of vectors) if (!drawings.has(item.source.svg)) drawings.set(item.source.svg, await options.png!(item.source.svg, Math.min(3000, Math.max(8, Math.round((item.box.width / 72) * 220)))))

  const headingFrames: Array<{ x: number; y: number; width: number; height: number; run: Run }> = []
  const slides = pages.map((page, index) => {
    const links: Array<[string, string, string]> = []
    const link = (type: string, target: string) => { const found = links.find(entry => entry[2] === target); if (found) return found[0]; const id = `rId${links.length + 2}`; links.push([id, type, target]); return id }
    const context: SlideContext = {
      colours, families, metrics, ...(page.heading ? { heading: page.heading } : {}),
      picture: source => 'bytes' in source
        ? { id: link(`${OFFICE}/image`, `../media/${store(source.bytes, source.format === 'png' ? 'png' : 'jpg')}`) }
        : { id: link(`${OFFICE}/image`, `../media/${store(drawings.get(source.svg)!, 'png')}`), svgId: link(`${OFFICE}/image`, `../media/${store(strToU8(source.svg), 'svg')}`) },
    }
    const { background, items } = scenes[index]!
    const { xml: body, title } = slideShapes(items, context)
    if (title && page.section) {
      const item = items.find(entry => entry.type === 'text' && entry.text.replace(/\s+/g, ' ').trim().toLowerCase() === page.heading!.replace(/\s+/g, ' ').trim().toLowerCase())
      if (item?.type === 'text' && item.align === 'l' && !item.rotate) headingFrames.push({ ...textFrame(item, metrics).box, run: item.paragraphs[0]!.runs[0]! })
    }
    put(`ppt/slides/slide${index + 1}.xml`, `${HEAD}<p:sld ${NS}><p:cSld${page.title ? ` name="${xmlValue(page.title)}"` : ''}>${background ? `<p:bg><p:bgPr><a:solidFill>${colourXml(background, colours)}</a:solidFill><a:effectLst/></p:bgPr></p:bg>` : ''}<p:spTree>${TREE}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`)
    return { title, links, background }
  })
  slides.forEach((slide, index) => {
    put(`ppt/slides/_rels/slide${index + 1}.xml.rels`, relationships([['rId1', `${OFFICE}/slideLayout`, `../slideLayouts/slideLayout${slide.title ? 2 : 3}.xml`], ...slide.links]))
    overrides.push([`/ppt/slides/slide${index + 1}.xml`, `${TYPE}.slide+xml`])
  })

  // The master and its layouts, from the pages themselves: a new slide starts on the usual ground with its title
  // where the others have theirs.
  const headingFrame = commonest(headingFrames, frame => `${Math.round(frame.x)},${Math.round(frame.y)},${Math.round(frame.run.size)}`) ?? null
  const ground: Paint = commonest(slides.flatMap(slide => (slide.background ? [slide.background] : [])), paint => paint.hex) ?? { hex: palette.lt1!, alpha: 1 }
  const margin = headingFrame ? Math.min(headingFrame.x, width * 0.3) : width * 0.06
  const bright = parseInt(ground.hex.slice(0, 2), 16) * 0.299 + parseInt(ground.hex.slice(2, 4), 16) * 0.587 + parseInt(ground.hex.slice(4), 16) * 0.114
  const ink: Paint = { hex: bright > 140 ? palette.dk1! : palette.lt1!, alpha: 1 }
  const titleRun: Run = headingFrame ? { ...headingFrame.run, paint: ink } : { text: '', family: headingFont, size: height * 0.055, bold: false, italic: false, paint: ink, tracking: 0 }
  const bodyRun: Run = { text: '', family: bodyFont, size: Math.max(12, Math.min(titleRun.size * 0.6, height * 0.035)), bold: false, italic: false, paint: ink, tracking: 0 }
  const titleTop = headingFrame ? Math.min(headingFrame.y, height * 0.3) : height * 0.08
  const titleBox = { x: margin, y: titleTop, width: width - 2 * margin, height: titleRun.size * 1.5 }
  const bodyBox = { x: margin, y: titleTop + titleBox.height * 1.5, width: width - 2 * margin, height: height - margin - titleTop - titleBox.height * 1.5 }
  const place = (box: typeof titleBox) => `<a:xfrm><a:off x="${emu(box.x)}" y="${emu(box.y)}"/><a:ext cx="${emu(box.width)}" cy="${emu(box.height)}"/></a:xfrm>`
  const placeholder = (id: number, type: 'title' | 'body', onMaster: boolean) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${type === 'title' ? 'Title' : 'Text'}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}"${type === 'body' ? ' idx="1"' : ''}/></p:nvPr></p:nvSpPr><p:spPr>${onMaster ? `${place(type === 'title' ? titleBox : bodyBox)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` : ''}</p:spPr><p:txBody>${onMaster ? '<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:normAutofit/></a:bodyPr>' : '<a:bodyPr/>'}<a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>${type === 'title' ? 'Click to add a title' : 'Click to add text'}</a:t></a:r></a:p></p:txBody></p:sp>`
  const level = (n: number, run: Run, space: number) => `<a:lvl${n}pPr marL="0" indent="0" algn="l"><a:spcBef><a:spcPts val="${space}"/></a:spcBef><a:buNone/>${runProperties(run, { colours, families }, 'a:defRPr').replace(/ (lang|dirty)="[^"]*"/g, '')}</a:lvl${n}pPr>`
  put('ppt/slideMasters/slideMaster1.xml', `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill>${colourXml(ground, colours)}</a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>${TREE}${placeholder(2, 'title', true)}${placeholder(3, 'body', true)}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>${[1, 2, 3].map(n => `<p:sldLayoutId id="${2147483648 + n}" r:id="rId${n}"/>`).join('')}</p:sldLayoutIdLst><p:txStyles><p:titleStyle>${level(1, titleRun, 0)}</p:titleStyle><p:bodyStyle>${[1, 2, 3, 4, 5].map(n => level(n, { ...bodyRun, size: bodyRun.size * (n === 1 ? 1 : 0.85) }, 600)).join('')}</p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>`)
  put('ppt/slideMasters/_rels/slideMaster1.xml.rels', relationships([...[1, 2, 3].map(n => [`rId${n}`, `${OFFICE}/slideLayout`, `../slideLayouts/slideLayout${n}.xml`] as const), ['rId4', `${OFFICE}/theme`, '../theme/theme1.xml']]))
  const layouts: Array<[string, string, string]> = [['Title and text', 'tx', placeholder(2, 'title', false) + placeholder(3, 'body', false)], ['Title only', 'titleOnly', placeholder(2, 'title', false)], ['Blank', 'blank', '']]
  layouts.forEach(([name, type, body], index) => {
    put(`ppt/slideLayouts/slideLayout${index + 1}.xml`, `${HEAD}<p:sldLayout ${NS} type="${type}" preserve="1"><p:cSld name="${name}"><p:spTree>${TREE}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`)
    put(`ppt/slideLayouts/_rels/slideLayout${index + 1}.xml.rels`, relationships([['rId1', `${OFFICE}/slideMaster`, '../slideMasters/slideMaster1.xml']]))
    overrides.push([`/ppt/slideLayouts/slideLayout${index + 1}.xml`, `${TYPE}.slideLayout+xml`])
  })
  put('ppt/theme/theme1.xml', themeXml(theme.name ?? options.title ?? 'Theme', palette, headingFont, bodyFont))

  // Fonts, a family to an entry.
  const main: Array<[string, string, string]> = [['rId1', `${OFFICE}/slideMaster`, 'slideMasters/slideMaster1.xml'], ['rId2', `${OFFICE}/theme`, 'theme/theme1.xml']]
  const embedded = new Map<string, Partial<Record<FontEmbedding['slot'], string>>>()
  report.forEach((entry, index) => {
    if (!entry.embedded) { notices.push(`${entry.family} is not in the file (${entry.reason}); install it, or PowerPoint uses another typeface.`); return }
    const number = main.length - 1
    try {
      parts[`ppt/fonts/font${number}.fntdata`] = writeFntData(wanted[index]!.bytes, entry.family, { regular: 'Regular', bold: 'Bold', italic: 'Italic', boldItalic: 'Bold Italic' }[entry.slot])
    } catch (error) { notices.push(`${entry.family} is not in the file (${(error as Error).message}).`); return }
    const id = `rId${main.length + 1}`
    main.push([id, `${OFFICE}/font`, `fonts/font${number}.fntdata`])
    embedded.set(entry.family, { ...embedded.get(entry.family), [entry.slot]: id })
  })
  for (const family of used) if (!faces.some(face => face.family.trim().toLowerCase() === family)) notices.push(`${runs.find(run => run.family.toLowerCase() === family)?.family ?? family} is not in the file; it must be installed where the slides are shown.`)

  const slideIds = pages.map((_, index) => { const id = `rId${main.length + 1}`; main.push([id, `${OFFICE}/slide`, `slides/slide${index + 1}.xml`]); return { id, number: 256 + index } })
  main.push([`rId${main.length + 1}`, `${OFFICE}/presProps`, 'presProps.xml'], [`rId${main.length + 2}`, `${OFFICE}/viewProps`, 'viewProps.xml'], [`rId${main.length + 3}`, `${OFFICE}/tableStyles`, 'tableStyles.xml'])
  const sections: Array<{ name: string; ids: number[] }> = []
  if (pages.some(page => page.section)) pages.forEach((page, index) => {
    const name = page.section ?? sections.at(-1)?.name ?? options.title ?? 'Start'
    if (sections.at(-1)?.name !== name) sections.push({ name, ids: [] })
    sections.at(-1)!.ids.push(slideIds[index]!.number)
  })
  const sectionList = sections.length ? `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${sections.map((section, index) => `<p14:section name="${xmlValue(section.name)}" id="{00000000-0000-4000-8000-${(index + 1).toString(16).toUpperCase().padStart(12, '0')}}"><p14:sldIdLst>${section.ids.map(id => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst></p14:section>`).join('')}</p14:sectionLst></p:ext></p:extLst>` : ''
  const fontList = embedded.size ? `<p:embeddedFontLst>${[...embedded].map(([family, slots]) => `<p:embeddedFont><p:font typeface="${xmlValue(family)}"/>${(['regular', 'bold', 'italic', 'boldItalic'] as const).map(slot => (slots[slot] ? `<p:${slot} r:id="${slots[slot]}"/>` : '')).join('')}</p:embeddedFont>`).join('')}</p:embeddedFontLst>` : ''
  put('ppt/presentation.xml', `${HEAD}<p:presentation ${NS}${embedded.size ? ' embedTrueTypeFonts="1"' : ''}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slideIds.map(({ id, number }) => `<p:sldId id="${number}" r:id="${id}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${emu(width)}" cy="${emu(height)}"/><p:notesSz cx="6858000" cy="9144000"/>${fontList}${sectionList}</p:presentation>`)
  put('ppt/_rels/presentation.xml.rels', relationships(main))
  put('ppt/presProps.xml', `${HEAD}<p:presentationPr ${NS}/>`)
  put('ppt/viewProps.xml', `${HEAD}<p:viewPr ${NS}/>`)
  put('ppt/tableStyles.xml', `${HEAD}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`)
  const element = (tag: string, value: string | undefined) => (value ? `<${tag}>${xmlValue(value)}</${tag}>` : '')
  put('docProps/core.xml', `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${element('dc:title', options.title)}${element('dc:subject', options.subject)}${element('dc:creator', options.author ?? 'document-kit')}</cp:coreProperties>`)
  put('docProps/app.xml', `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>document-kit</Application><Slides>${pages.length}</Slides></Properties>`)
  put('_rels/.rels', relationships([['rId1', `${OFFICE}/officeDocument`, 'ppt/presentation.xml'], ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'], ['rId3', `${OFFICE}/extended-properties`, 'docProps/app.xml']]))
  overrides.push(['/ppt/presentation.xml', `${TYPE}.presentation.main+xml`], ['/ppt/slideMasters/slideMaster1.xml', `${TYPE}.slideMaster+xml`], ['/ppt/presProps.xml', `${TYPE}.presProps+xml`], ['/ppt/viewProps.xml', `${TYPE}.viewProps+xml`], ['/ppt/tableStyles.xml', `${TYPE}.tableStyles+xml`], ['/ppt/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml'], ['/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'], ['/docProps/app.xml', 'application/vnd.openxmlformats-officedocument.extended-properties+xml'])
  const defaults = [['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', 'application/xml'], ['png', 'image/png'], ['jpg', 'image/jpeg'], ['svg', 'image/svg+xml'], ['fntdata', 'application/x-fontdata']]
  const types = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults.map(([extension, type]) => `<Default Extension="${extension}" ContentType="${type}"/>`).join('')}${overrides.map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`).join('')}</Types>`
  // The part list comes first, and the dates are fixed, so the same pages always give the same file.
  const bytes = zipSync({ '[Content_Types].xml': strToU8(types), ...parts }, { level: 6, mtime: new Date(1980, 0, 2) })
  return { bytes, notices: [...new Set(notices)], fonts: report }
}
