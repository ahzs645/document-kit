import type { FigureBlock, ImageData } from '../model/types'
import { imageInfo } from '../model/image'

export interface DiagramSource {
  renderer: string
  source: unknown
}
export type DiagramArtwork =
  | {
      svg: string
      /** The width it was drawn to be printed at, points (`ImageData.printWidth`). */
      printWidth?: number
    }
  | ImageData
export interface DiagramAdapter {
  id: string
  /** Keep trusted, self-contained artwork alongside the Word raster. */
  preserveSvg?: boolean
  render: (source: unknown) => DiagramArtwork | Promise<DiagramArtwork>
}
export type Rasterize = (svg: string, width: number) => Uint8Array | Promise<Uint8Array>

/** The least a raster of artwork with a printed width may have, as journals ask of a figure. */
const PRINT_DPI = 300
const POINTS_PER_MM = 72 / 25.4

/** The proportions of an SVG, from its root's viewBox. */
function svgSize(svg: string): { width: number; height: number } | undefined {
  const box = /<svg\b[^>]*?\sviewBox\s*=\s*["']([^"']+)["']/i.exec(svg)?.[1]?.trim().split(/[\s,]+/).map(Number)
  const [, , width, height] = box ?? []
  return width! > 0 && height! > 0 ? { width: width!, height: height! } : undefined
}

/** The printed width GraphKit writes on the root of artwork drawn for a page, points. */
function svgPrintWidth(svg: string): number | undefined {
  const mm = Number(/<svg\b[^>]*?\sdata-width-mm\s*=\s*["']([\d.]+)["']/i.exec(svg)?.[1])
  return mm > 0 ? mm * POINTS_PER_MM : undefined
}

/** A registry belongs to its consumer. Adapters can capture a theme, worker, or font provider. */
export function createDiagramRegistry(adapters: readonly DiagramAdapter[], rasterize?: Rasterize) {
  const byId = new Map<string, DiagramAdapter>()
  for (const adapter of adapters) {
    if (!/^[a-z][a-z0-9-]*$/.test(adapter.id) || byId.has(adapter.id))
      throw new Error('Invalid or duplicate diagram renderer: ' + adapter.id)
    byId.set(adapter.id, adapter)
  }
  async function render(spec: DiagramSource) {
    const adapter = byId.get(spec.renderer)
    if (!adapter) throw new Error('Unknown diagram renderer: ' + spec.renderer)
    return adapter.render(spec.source)
  }
  async function image(spec: DiagramSource, pixelWidth = 2400): Promise<ImageData> {
    const art = await render(spec)
    if ('bytes' in art) return checked(art, spec)
    if (!rasterize) throw new Error('SVG diagram output needs a rasterizer for Word.')
    const { svg, printWidth } = art
    const wanted = printWidth === undefined ? pixelWidth : Math.max(pixelWidth, Math.ceil((printWidth / 72) * PRINT_DPI))
    return checked({
      bytes: await rasterize(svg, wanted),
      ...(byId.get(spec.renderer)?.preserveSvg ? { svg } : {}),
      // The size comes from the drawing, not from its raster, whose height is rounded to a whole pixel.
      ...(printWidth === undefined ? {} : { ...svgSize(svg), printWidth }),
    }, spec)
  }
  function checked(result: ImageData, spec: DiagramSource): ImageData {
    if (!imageInfo(result.bytes))
      throw new Error('Diagram renderer returned an unsupported image: ' + spec.renderer)
    return result
  }
  async function figure(
    spec: DiagramSource,
    options: Omit<FigureBlock, 'type' | 'image'> = {},
  ): Promise<FigureBlock> {
    return { ...options, type: 'figure', image: await image(spec) }
  }
  return { render, image, figure }
}

/** Use an initialized Mermaid instance in a browser, or supply a host function for Node or a worker. */
export function mermaidAdapter(
  engine:
    | { render(id: string, source: string): Promise<{ svg: string }> }
    | ((definition: string) => Promise<DiagramArtwork>),
): DiagramAdapter {
  return {
    id: 'mermaid',
    async render(source) {
      if (typeof source !== 'string' || !source.trim()) throw new Error('Expected Mermaid diagram text.')
      if (typeof engine === 'function') return engine(source)
      const result = await engine.render('diagram-' + crypto.randomUUID(), source)
      return { svg: result.svg }
    },
  }
}

/** Presentation settings laid under every chart's own `publication` object; the chart's own settings win one by one. */
export interface GraphKitDefaults {
  publication?: Readonly<Record<string, unknown>>
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

/**
 * Supply renderChartSvg from @ahzs645/graph-kit/report, or a host renderer that additionally understands the
 * application's own chart kinds. No global state. A chart drawn for print carries its printed width into the document:
 * the `data-width-mm` GraphKit writes on its SVG, else the `publication.widthMm` of its spec. `defaults` is a house style.
 */
export function graphKitAdapter(renderChartSvg: (source: unknown) => string, defaults: GraphKitDefaults = {}): DiagramAdapter {
  return {
    id: 'graph-kit',
    preserveSvg: true,
    render(source) {
      const spec = defaults.publication && isObject(source)
        ? { ...source, publication: { ...defaults.publication, ...(isObject(source.publication) ? source.publication : {}) } }
        : source
      const svg = renderChartSvg(spec)
      if (!svg?.trim()) throw new Error('GraphKit returned no artwork.')
      const stated = isObject(spec) && isObject(spec.publication) ? spec.publication.widthMm : undefined
      const printWidth = svgPrintWidth(svg) ?? (typeof stated === 'number' && stated > 0 ? stated * POINTS_PER_MM : undefined)
      return { svg, ...(printWidth === undefined ? {} : { printWidth }) }
    },
  }
}

export type DiagramRegistry = ReturnType<typeof createDiagramRegistry>
