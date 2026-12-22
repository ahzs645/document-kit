# Editable slides from drawn pages: `document-kit/pptx`

`writePptx` takes pages drawn as SVG and writes a PowerPoint file people can edit. It is for designed pages, where
the layout matters: a brand guide, a poster set, a dashboard. For a reading document in the block model, use
`writeSlides` from `document-kit/guides`.

```ts
import { writePptx } from 'document-kit/pptx'

const { bytes, notices, fonts } = await writePptx(
  [{ title: 'Colour', section: 'Colour', heading: 'Our colours', width: 960, height: 540, svg }],
  {
    title: 'Example guide',
    author: 'Example',
    theme: { dark: '#14171A', light: '#FFFFFF', accents: ['#1F4E46', '#CFE4DC'], headingFont: 'Inter Display', bodyFont: 'Inter' },
    fonts: [{ family: 'Inter', bytes: inter }],
    png: (svg, width) => drawPng(svg, width),
  },
)
```

Page sizes are in points and every page of a deck has the same size. Nothing is fetched: pictures are data URIs and
fonts are bytes.

## What each part becomes

| In the drawing | On the slide |
|---|---|
| `<text>` | A text box with its typeface, size, weight, colour, letter spacing, alignment and turn |
| `<text>` with a `<tspan x y>` for each line | One text box. Lines marked `data-wrap="soft"` join their paragraph and re-wrap; others start a new one |
| `<rect>`, `<circle>`, `<ellipse>`, straight lines | The PowerPoint shape, with its fill, outline, dashes and see-through |
| Other shapes and paths | A freeform. Overlapping outlines stay solid and counters stay open |
| A linear gradient | A gradient fill |
| PNG and JPEG `<image>` | A picture, cropped as drawn, so *Change Picture* keeps the frame |
| A full-page rectangle first | The slide's background |
| A clip that cuts nothing, a plain box or a photograph | Nothing extra: the shapes or the crop |
| Any other clip, a mask, filter, blend, radial gradient, `<use>`, `<style>` | One picture of that part (SVG, with the PNG from `png`). Words inside a clip or blend are lifted out and stay text |

## Hints a drawing can give

| Attribute | On | Meaning |
|---|---|---|
| `data-wrap-width` | `<text>` | The width the paragraph wraps in, in the drawing's units |
| `data-leading` | `<text>` | Baseline to baseline |
| `data-width` | `<text>` | The measured width of a single line |
| `data-wrap="soft"` | `<tspan>` | This line only continues the one above |
| `data-highlight` | `<tspan>` | A highlight colour behind the words |
| `data-name` | any | The object's name. A group with a name stays a group |
| `data-role="picture"` | any | Keep this part as one picture, words included |

## Theme, titles and sections

Colours in `theme` are used by name wherever a page draws exactly that colour, and the heading and body families are
the theme's fonts, so *Design → Variants* restyles the deck. `heading` names the words that are the slide's title.
`section` groups slides in PowerPoint's own sections. Three layouts (*Title and text*, *Title only*, *Blank*) take
their ground, title place and type from the pages, for slides added later.

## Fonts

Faces are embedded by the same licence rules as a Word file (`fontEmbeddingReport`): TrueType outlines whose
permission is installable or editable. The rest are listed in `notices`. Desktop PowerPoint reads embedded fonts;
other programs need them installed. Text is placed from each face's own measurements, so pass every face the pages
use, including ones that cannot be embedded.

## What to expect

A slide program lays out text itself. With the fonts present lines fall where they were drawn; with a substitute they
can shift or re-wrap. The files are checked against the Office Open XML schemas and in LibreOffice.
