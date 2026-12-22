/** One slide's shapes as PresentationML. */
import { solidParts, transformPath, type Box, type Segment } from './geometry'
import type { FontMetrics } from './eot'
import type { Gradient, Item, Line, Paint, PictureItem, Run, ShapeItem, TextItem } from './scene'

export interface SlideContext {
  /** Theme names for colours and families, so a change of theme changes the slides. */
  colours: ReadonlyMap<string, string>
  families: ReadonlyMap<string, string>
  metrics: (run: Run) => FontMetrics
  /** Registers a picture and gives its relationship ids. */
  picture: (source: PictureItem['source'], box: Box) => { id: string; svgId?: string }
  heading?: string
}

export const EMU = 12700
export const emu = (points: number) => Math.round(points * EMU)
export const xml = (text: string) => text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const percent = (share: number) => Math.round(share * 100000)
const flat = (text: string) => text.replace(/\s+/g, ' ').trim().toLowerCase()

export function colourXml(paint: Paint, colours: ReadonlyMap<string, string>): string {
  const theme = colours.get(paint.hex)
  const alpha = paint.alpha < 0.999 ? `<a:alpha val="${percent(Math.max(0, paint.alpha))}"/>` : ''
  const [tag, value] = theme ? ['schemeClr', theme] : ['srgbClr', paint.hex]
  return alpha ? `<a:${tag} val="${value}">${alpha}</a:${tag}>` : `<a:${tag} val="${value}"/>`
}
const fillXml = (fill: Paint | Gradient | null, colours: ReadonlyMap<string, string>) => {
  if (!fill) return '<a:noFill/>'
  if ('hex' in fill) return `<a:solidFill>${colourXml(fill, colours)}</a:solidFill>`
  return `<a:gradFill rotWithShape="1"><a:gsLst>${fill.stops.map(stop => `<a:gs pos="${percent(stop.offset)}">${colourXml(stop, colours)}</a:gs>`).join('')}</a:gsLst><a:lin ang="${Math.round(fill.angle * 60000) % 21600000}" scaled="1"/></a:gradFill>`
}
const lineXml = (line: Line | null, colours: ReadonlyMap<string, string>) => {
  if (!line) return '<a:ln><a:noFill/></a:ln>'
  const dashes = line.dash.length % 2 ? [...line.dash, ...line.dash] : line.dash
  const stops = Array.from({ length: dashes.length / 2 }, (_, i) => `<a:ds d="${Math.max(1000, percent(dashes[i * 2]! / line.width))}" sp="${percent(dashes[i * 2 + 1]! / line.width)}"/>`).join('')
  return `<a:ln w="${Math.max(1, emu(line.width))}" cap="${line.cap}"><a:solidFill>${colourXml(line.paint, colours)}</a:solidFill>${stops ? `<a:custDash>${stops}</a:custDash>` : ''}${line.join === 'miter' ? '<a:miter lim="400000"/>' : `<a:${line.join}/>`}</a:ln>`
}
const xfrm = (box: Box, rotate = 0, flip = false) => `<a:xfrm${rotate ? ` rot="${Math.round((((rotate % 360) + 360) % 360) * 60000)}"` : ''}${flip ? ' flipV="1"' : ''}><a:off x="${emu(box.x)}" y="${emu(box.y)}"/><a:ext cx="${Math.max(0, emu(box.width))}" cy="${Math.max(0, emu(box.height))}"/></a:xfrm>`

function pathXml(path: Segment[], box: Box, evenOdd: boolean, filled: boolean): string {
  const [w, h] = [Math.max(1, emu(box.width)), Math.max(1, emu(box.height))]
  const local = transformPath(path, [EMU, 0, 0, EMU, -box.x * EMU, -box.y * EMU])
  const point = (x: number, y: number) => `<a:pt x="${Math.round(x)}" y="${Math.round(y)}"/>`
  const draw = (segments: Segment[]) => segments.map(s => (s.type === 'Z' ? '<a:close/>' : s.type === 'M' ? `<a:moveTo>${point(s.x, s.y)}</a:moveTo>` : s.type === 'L' ? `<a:lnTo>${point(s.x, s.y)}</a:lnTo>` : `<a:cubicBezTo>${point(s.x1, s.y1)}${point(s.x2, s.y2)}${point(s.x, s.y)}</a:cubicBezTo>`)).join('')
  const parts = evenOdd || !filled ? [local] : solidParts(local)
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>${parts.map(part => `<a:path w="${w}" h="${h}"${filled ? '' : ' fill="none"'}>${draw(part)}</a:path>`).join('')}</a:pathLst></a:custGeom>`
}

export function runProperties(run: Run, context: Pick<SlideContext, 'colours' | 'families'>, tag = 'a:rPr'): string {
  const face = context.families.get(run.family.toLowerCase()) ?? xml(run.family)
  const [ea, cs] = /^\+m[jn]-lt$/.test(face) ? [face.replace('lt', 'ea'), face.replace('lt', 'cs')] : [face, face]
  return `<${tag} lang="en-US" sz="${Math.max(100, Math.round(run.size * 100))}" b="${run.bold ? 1 : 0}" i="${run.italic ? 1 : 0}"${Math.abs(run.tracking) > 0.005 ? ` spc="${Math.round(run.tracking * 100)}"` : ''} dirty="0"><a:solidFill>${colourXml(run.paint, context.colours)}</a:solidFill>${run.highlight ? `<a:highlight>${colourXml({ hex: run.highlight, alpha: 1 }, context.colours)}</a:highlight>` : ''}<a:latin typeface="${face}"/><a:ea typeface="${ea}"/><a:cs typeface="${cs}"/></${tag}>`
}

/** The box a text item takes on the slide, and the line spacing that puts its lines where they were drawn. */
export function textFrame(item: TextItem, metrics: SlideContext['metrics']): { box: Box; spacing: number } {
  const first = item.paragraphs[0]!.runs.reduce((most, run) => (run.size > most.size ? run : most))
  const { ascent, descent } = metrics(first)
  const natural = (ascent + descent) * first.size
  const leading = item.leading ?? natural
  const longest = Math.max(...item.text.split('\n').map(line => line.length))
  const drawn = item.width ?? longest * first.size * 0.56
  // A little room to spare: another program's letter spacing must not push a word to the next line.
  const width = item.wraps ? drawn + Math.max(0.75, first.size * 0.05) : drawn
  const x = item.align === 'l' ? item.x : item.align === 'ctr' ? item.x - width / 2 : item.x - width
  const height = item.lines * leading + item.paragraphs.reduce((sum, paragraph) => sum + paragraph.before, 0)
  // Line spacing opens (or closes) above every line, the first one too.
  const top = item.y - ascent * first.size - (leading - natural)
  if (!item.rotate) return { box: { x, y: top, width, height }, spacing: leading / natural }
  // A turned box turns about its middle, a drawn line about its baseline.
  const angle = (item.rotate * Math.PI) / 180
  const [dx, dy] = [x + width / 2 - item.x, top + height / 2 - item.y]
  return { box: { x: item.x + dx * Math.cos(angle) - dy * Math.sin(angle) - width / 2, y: item.y + dx * Math.sin(angle) + dy * Math.cos(angle) - height / 2, width, height }, spacing: leading / natural }
}

export function slideShapes(items: readonly Item[], context: SlideContext): { xml: string; title: boolean } {
  let next = 1
  let title = false
  const ids = (name: string, label?: string) => { next += 1; return `<p:cNvPr id="${next}" name="${xml(label && label.length < 60 ? label : `${name} ${next - 1}`)}"${label ? ` descr="${xml(label)}"` : ''}/>` }

  const shape = (item: ShapeItem): string => {
    const { geometry, box } = item
    const paint = `${fillXml(item.fill, context.colours)}${lineXml(item.line, context.colours)}`
    if (geometry.kind === 'line') return `<p:cxnSp><p:nvCxnSpPr>${ids('Line', item.label)}<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(box, 0, geometry.flip)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${lineXml(item.line, context.colours)}</p:spPr></p:cxnSp>`
    const form = geometry.kind === 'path' ? pathXml(geometry.path, box, geometry.evenOdd, Boolean(item.fill))
      : geometry.kind === 'ellipse' ? '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        : geometry.radius > 0.01 ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${Math.min(50000, percent(geometry.radius / Math.min(box.width, box.height)))}"/></a:avLst></a:prstGeom>` : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    return `<p:sp><p:nvSpPr>${ids(geometry.kind === 'path' ? 'Shape' : geometry.kind === 'ellipse' ? 'Circle' : 'Box', item.label)}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(box, item.rotate)}${form}${paint}</p:spPr></p:sp>`
  }

  const picture = (item: PictureItem): string => {
    const { id, svgId } = context.picture(item.source, item.box)
    const crop = 'bytes' in item.source ? item.source.crop : undefined
    const cut = crop && Object.values(crop).some(side => side > 0.0005) ? `<a:srcRect l="${percent(crop.left)}" t="${percent(crop.top)}" r="${percent(crop.right)}" b="${percent(crop.bottom)}"/>` : ''
    const vector = svgId ? `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${svgId}"/></a:ext></a:extLst>` : ''
    const form = item.radius ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${Math.min(50000, percent(item.radius / Math.min(item.box.width, item.box.height)))}"/></a:avLst></a:prstGeom>` : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    return `<p:pic><p:nvPicPr>${ids('Picture', item.label)}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${id}">${vector}</a:blip>${cut}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(item.box, item.rotate)}${form}</p:spPr></p:pic>`
  }

  const text = (item: TextItem): string => {
    const { box, spacing } = textFrame(item, context.metrics)
    const isTitle = !title && context.heading != null && flat(item.text) === flat(context.heading)
    if (isTitle) title = true
    const name = isTitle ? 'Title' : item.text.replace(/\s+/g, ' ').slice(0, 40)
    next += 1
    // Every property is written, so a layout's own title style never moves or recolours what was drawn.
    const paragraphs = item.paragraphs.map(({ runs, before }) => `<a:p><a:pPr marL="0" indent="0" algn="${item.align}"><a:lnSpc><a:spcPct val="${percent(spacing)}"/></a:lnSpc><a:spcBef><a:spcPts val="${Math.round(before * 100)}"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buNone/></a:pPr>${runs.map(run => `<a:r>${runProperties(run, context)}<a:t>${xml(run.text)}</a:t></a:r>`).join('')}</a:p>`).join('')
    return `<p:sp><p:nvSpPr><p:cNvPr id="${next}" name="${xml(name)}"/><p:cNvSpPr${isTitle ? '' : ' txBox="1"'}>${isTitle ? '<a:spLocks noGrp="1"/>' : ''}</p:cNvSpPr><p:nvPr>${isTitle ? '<p:ph type="title"/>' : ''}</p:nvPr></p:nvSpPr><p:spPr>${xfrm(box, item.rotate)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="${item.wraps ? 'square' : 'none'}" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="t"><a:${item.wraps ? 'noAutofit' : 'spAutoFit'}/></a:bodyPr><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`
  }

  const draw = (item: Item): string => {
    if (item.type === 'text') return text(item)
    if (item.type === 'shape') return shape(item)
    if (item.type === 'picture') return picture(item)
    const frame = xfrm(item.box)
    const child = frame.replace(/<a:off ([^>]*)\/><a:ext ([^>]*)\/>/, (whole, off: string, ext: string) => `${whole}<a:chOff ${off}/><a:chExt ${ext}/>`)
    return `<p:grpSp><p:nvGrpSpPr>${ids('Group', item.label)}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${child}</p:grpSpPr>${item.items.map(draw).join('')}</p:grpSp>`
  }
  return { xml: items.map(draw).join(''), title }
}
