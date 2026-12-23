# Diagram renderers

A diagram is a JSON object with a `renderer` ID and a renderer-specific `source`. A local registry resolves that object to SVG or image bytes. Use `registry.figure` for a native Document Kit figure, `registry.image` to bind a picture to a recipe, or `registry.render` to keep the artwork. The host supplies fonts and SVG rasterization for Word. The core registry has no dependency on D3, Mermaid, a browser DOM or a network connection.

```ts
import { createDiagramRegistry, mermaidAdapter } from 'document-kit/diagrams'
import { d3Adapter } from 'document-kit/diagrams/d3'

// mermaid is the host's configured, locally bundled Mermaid instance.
// svgToPng returns PNG bytes at the requested width.
const registry = createDiagramRegistry([
  d3Adapter({ accent: '#17426b', onAccent: '#ffffff' }),
  mermaidAdapter(mermaid),
  { id: 'another-engine', render: source => localEngine.render(source) }
], svgToPng)

const graph = await registry.figure({
  renderer: 'd3', source: { type: 'gantt', title: 'Delivery schedule',
    data: { unit: 'Week', tasks: [{ label: 'Build', start: 0, end: 3 }, { label: 'Launch', start: 3 }] } }
}, { alt: 'Three weeks of implementation followed by launch.', fit: { width: 450, height: 250 } })
```

Each adapter returns `{svg}` or Document Kit image data such as `{bytes: pngBytes}`. A Node host can pass an asynchronous drawing callback to `mermaidAdapter`. Adapters are registered by application code. JSON documents carry only renderer names and data.

## D3 templates

[The gallery](../examples/diagrams/gallery.json) contains runnable sources for all ten templates. D3 specifications accept `type`, `title`, `data`, and optional `width`, `height` and `theme`. Geometry uses the requested width. Height defaults to the space needed for content. Brand colours, body size and font can be set once on the adapter or overridden on a diagram. Supply a font measurement and outline provider for reproducible print typography.

| Type | Data |
|---|---|
| org-chart | Nodes with IDs, parent IDs, labels, details and optional member lists |
| gantt | Tasks with numeric offsets or ISO dates on a single axis. Omit the end for a milestone |
| flowchart | ID-labelled nodes on a column and row grid and directed connections. Optional via points use grid coordinates |
| timeline | Ordered steps with labels and optional detail |
| circular-process | A numbered loop and its step descriptions |
| network | ID-labelled nodes and edges on a deterministic radial layout |
| bars | Labelled signed values and an optional unit suffix |
| metrics | Labelled display values in a grid |
| overlap | Two named intersecting sets |
| footprint | Normalized x/y points, marker radii and direction labels |

Use `diagramTypes` to enumerate the built-in templates. A new engine implements the same adapter interface. D3's [example gallery](https://observablehq.com/@d3/gallery) provides additional layout ideas.

## GraphKit charts in reports

Use the browser-independent entry point of [GraphKit](https://github.com/ahzs645/graph-kit). Register it once per consumer. Keep the rendering function and rasterizer in application code. Only the serializable chart specification travels with the recipe or its data.

```ts
import { renderChartSvg } from '@ahzs645/graph-kit/report'
import { createDiagramRegistry, graphKitAdapter } from 'document-kit/diagrams'
import { compileRecipe, renderRecipeWithCharts, sharedLibrary } from 'document-kit/recipe'

const diagrams = createDiagramRegistry([graphKitAdapter(renderChartSvg)], svgToPng)
const compiled = compileRecipe({
  kind: 'recipe', id: 'readings', name: 'Readings',
  sections: [{ parts: [{ use: 'figure', with: {
    image: { chart: '{{ plot }}', pixelWidth: 1800 }, caption: 'Response over time',
  } }] }],
}, sharedLibrary())
const plot = {
  kind: 'xy', version: 1,
  options: { view: 'line', width: 900, height: 480, legend: 'bottom', xLabel: 'Time (s)', yLabel: 'Response' },
  series: [{ name: 'Run A', points: [[0, 2], [1, 7], [2, 4]] }],
}
const { document } = await renderRecipeWithCharts(compiled, { plot }, diagrams)
```

The host's `svgToPng(svg, pixelWidth)` returns PNG bytes or a promise of them. The default width is 2400 pixels. Recipes accept integer widths from 1 to 8192. The registry also accepts `{ renderer: 'graph-kit', source: plot }` directly. The adapter preserves self-contained SVG and a raster fallback together. Only register trusted render functions that escape user text.

### Charts for a printed page

A GraphKit chart takes a `publication` object: its printed width, shape, type and line sizes, frame, ticks and legend. It travels in the chart's own JSON, so it works in a recipe, in `registry.figure`, `registry.image` and in a `figureGrid`.

```ts
const crossPlot = {
  kind: 'xy', version: 1,
  options: { view: 'scatter', width: 900, height: 480, legend: 'none', xLabel: 'Method A', yLabel: 'Method B' },
  series: [{ name: 'Pairs', points: [[0.4, 0.5], [1.1, 0.9], [2.0, 2.2]] }],
  publication: {
    preset: 'journal',
    widthMm: 90,                 // one column
    aspect: { mode: 'equal' },   // one range for both axes, a square panel
    referenceLines: [{ slope: 1, label: '1:1' }],
  },
}
await registry.figure({ renderer: 'graph-kit', source: crossPlot }, { caption: { text: 'Method B against method A.' } })
```

`aspect` is `{ mode: 'free' }`, `{ mode: 'equal' }`, `{ mode: 'panel', ratio }` (plot width over height) or `{ mode: 'units', ratio }` (drawn length of one Y unit over one X unit). GraphKit's `publicationFields` lists every setting with its limits and defaults, and refuses one it does not know.

A chart with a printed width is written at that width in Word, HTML and the PDF, so 8 pt text prints at 8 pt. `fit` does not apply to it. Only a narrower text column, table cell or page makes it smaller, and always in proportion. In a line of text it is fitted into the run's `width` and `height`. The registry asks the rasterizer for at least 300 dots per inch at the printed width, whatever `pixelWidth` says. The vectors are kept beside that raster.

Set a house style once on the adapter. A chart's own settings win, one by one:

```ts
graphKitAdapter(renderChartSvg, { publication: { preset: 'journal', widthMm: 90, fontFamily: 'Arial, Helvetica, sans-serif' } })
```

The PDF draws the chart's words with the fonts given to `document-kit/layout`, so supply the one the chart names. Any other picture can state its printed width itself: `image(png, { svg, printWidth: 255 })`, in points. A `cachedImage` keeps the width when it is `{ bytes, svg, printWidth }` and not bytes alone.

In a component, use `"image": { "chart": "{{ plot }}" }` anywhere an image goes, including an inline image. The chart can also be literal JSON containing nested tags. Each active loop iteration is evaluated independently. A missing specification follows ordinary missing-image rules. A failed render raises a recipe error with the image's path.

To reuse an already drawn image, supply `"cachedImage": "{{ png }}"` beside `chart`. The image wins and must be invalidated whenever the spec changes. This also works with synchronous `renderRecipe` in a worker without a canvas. A synchronous host can instead supply the `chartImage` option. Recipes without charts continue to use the existing API.
