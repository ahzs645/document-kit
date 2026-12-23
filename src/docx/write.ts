/** The Word writer: the block model to a .docx file's bytes, in a browser or in Node. */
import {
  Document as DocxDocument,
  Footer,
  Header,
  Packer,
  LineNumberRestartFormat,
  PageOrientation,
  Paragraph,
  Table,
  TableOfContents,
  VerticalAlignSection,
  type IPropertiesOptions,
  type ISectionOptions,
} from 'docx'
import {
  applyTextRules,
  expandDocument,
  fontEmbeddingReport,
  groupFonts,
  numberCaptions,
  pageBox,
  resolveTheme,
  styleTable,
  type CustomRegistry,
  type NamedFont,
  type StyleTable,
} from '../model/index'
import type { Block, Document, Section, TextStyle } from '../model/types'
import { writeBlocks } from './blocks'
import type { WriterContext } from './context'
import { Footnotes } from './footnotes'
import { normalizePackage } from './package'
import type { EmbeddedWorkbook } from './embedWorkbook'
import { createListRegistry, scalesSizes, stylesFor } from './styles'
import { hex, twips } from './units'

export interface WriteDocxOptions {
  /** Append a separate, editable Excel object to the document's last section. */
  embeddedWorkbook?: EmbeddedWorkbook
  /** Expanders for the document's custom blocks. A custom block of a kind not registered here stops the writer. */
  registry?: CustomRegistry
  /**
   * How text carrying a source tag is marked, by tag: `{ reviewer: { highlight: 'yellow' } }` sets apart every value
   * the reviewer gave. Unlisted tags, and every tag when this is absent, print plainly.
   */
  sourceStyles?: Readonly<Record<string, TextStyle>>
  /** A null table cell prints empty (default) or as a blank rule. */
  nullCells?: 'empty' | 'rule'
  /** The application named in the file's properties (`docProps/core.xml` creator), when the author is not given. */
  creator?: string
  /**
   * Fonts to embed in the file (Word's *Embed fonts*), by family name, so it shows in its own faces where they are
   * not installed, and `document-kit/layout` draws with them. Each face is checked first ({@link fontEmbeddingReport}
   * with target `docx`): only TrueType faces whose licence flags allow installable or editable embedding go in,
   * whole. A face that cannot (an OpenType CFF face, a restricted one) is left out; ask `fontEmbeddingReport` for the
   * list and the reasons.
   */
  embedFonts?: readonly NamedFont[]
}

const SECTION_ALIGN = {
  top: VerticalAlignSection.TOP,
  center: VerticalAlignSection.CENTER,
  bottom: VerticalAlignSection.BOTTOM,
} as const

/**
 * Writes the document as a Word file. Custom blocks are expanded through `options.registry` first; tables and figures
 * are numbered in reading order. Resolves to the file's bytes.
 */
export async function writeDocx(document: Document, options: WriteDocxOptions = {}): Promise<Uint8Array> {
  const docx = buildDocx(document, options)
  const bytes = await Packer.pack(docx, 'uint8array')
  const created = document.metadata?.created
  const modified = document.metadata?.modified
  const custom = document.metadata?.custom
  return normalizePackage(bytes, {
    ...(options.embeddedWorkbook ? { embeddedWorkbook: options.embeddedWorkbook } : {}),
    ...(created ? { created } : {}),
    ...(modified ? { modified } : {}),
    ...(custom && Object.keys(custom).length ? { customProperties: custom } : {}),
  })
}

/** The document as the docx library's object, before it is packed. */
function buildDocx(source: Document, options: WriteDocxOptions): DocxDocument {
  if (!source.sections.length) throw new Error('document-kit: a document needs at least one section')
  // Custom blocks first, so the text they become takes the rules too.
  const document = applyTextRules(expandDocument(source, options.registry)).document
  const theme = resolveTheme(document.theme)
  const styles: StyleTable = styleTable(theme, document.styles)
  const scaledSizes = scalesSizes(styles)
  const captions = numberCaptions(document)
  const lists = createListRegistry()
  const bookmarks = new Set<string>()
  const footnotes = new Footnotes(document.footnotes)
  let drawings = 0
  const nextDrawing = () => (drawings += 1)
  const sections = document.sections.map((section) => {
    const page = pageBox(section.page, theme)
    const context: WriterContext = {
      theme,
      page,
      width: page.contentWidth,
      part: 'body',
      captions,
      footnotes,
      bookmarks,
      sourceStyles: options.sourceStyles ?? {},
      nullCells: options.nullCells ?? 'empty',
      lists,
      styles,
      scaledSizes,
      nextDrawing,
    }
    return writeSection(section, context)
  })
  const metadata = document.metadata ?? {}
  return new DocxDocument({
    sections,
    styles: stylesFor(theme, styles),
    ...(theme.page.background ? { background: { color: hex(theme.page.background) } } : {}),
    ...(options.embedFonts?.length ? embeddedFonts(options.embedFonts) : {}),
    numbering: lists.numbering(),
    ...(footnotes.size && { footnotes: footnotes.definitions, features: { updateFields: true } }),
    ...(metadata.title ? { title: metadata.title } : {}),
    ...(metadata.subject ? { subject: metadata.subject } : {}),
    ...(metadata.description ? { description: metadata.description } : {}),
    ...(metadata.keywords?.length ? { keywords: metadata.keywords.join(', ') } : {}),
    creator: metadata.author ?? options.creator ?? 'document-kit',
    lastModifiedBy: metadata.author ?? options.creator ?? 'document-kit',
  })
}

type FontData = NonNullable<IPropertiesOptions['fonts']>[number]['data']

/** The faces that may be embedded, as the docx library's font table: one entry a family, its faces by slot. */
function embeddedFonts(fonts: readonly NamedFont[]) {
  const report = fontEmbeddingReport(fonts, 'docx')
  const allowed = fonts.filter((_, index) => report[index]!.embedded)
  const { families } = groupFonts(allowed)
  // The library types a face's bytes as Node's Buffer; it only slices and maps them, which a Uint8Array does too.
  const bytes = (font: NamedFont | undefined) =>
    font
      ? ((font.bytes instanceof Uint8Array ? font.bytes : new Uint8Array(font.bytes)) as unknown as FontData)
      : undefined
  const list = [...families.values()].flatMap(({ family, faces }) => {
    const regular = bytes(faces.regular ?? faces.bold)
    if (!regular) return []
    const bold = bytes(faces.bold)
    const italic = bytes(faces.italic)
    const boldItalic = bytes(faces.boldItalic)
    return [
      {
        name: family,
        data: regular,
        ...(bold && faces.regular ? { bold } : {}),
        ...(italic ? { italic } : {}),
        ...(boldItalic ? { boldItalic } : {}),
      },
    ]
  })
  return list.length ? { fonts: list } : {}
}

function lineNumbering(lines: true | { every?: number; restart?: 'page' | 'section' }) {
  const { every = 1, restart } = lines === true ? {} : lines
  if (!Number.isInteger(every) || every < 1) throw new Error('document-kit: lineNumbers.every must be a whole number from 1')
  return {
    countBy: every,
    restart:
      restart === 'page'
        ? LineNumberRestartFormat.NEW_PAGE
        : restart === 'section'
          ? LineNumberRestartFormat.NEW_SECTION
          : LineNumberRestartFormat.CONTINUOUS,
  }
}

function writeSection(section: Section, context: WriterContext): ISectionOptions {
  const { page } = context
  const part = (blocks: readonly Block[], kind: 'header' | 'footer'): Array<Paragraph | Table> => {
    // A table of contents has no place in a header or footer.
    const written = writeBlocks(blocks, { ...context, part: kind }).filter(
      (child): child is Paragraph | Table => !(child instanceof TableOfContents),
    )
    return written.length ? written : [new Paragraph({ style: kind === 'header' ? 'Header' : 'Footer', children: [] })]
  }
  const headers: { default?: Header; first?: Header } = {}
  const footers: { default?: Footer; first?: Footer } = {}
  if (section.header) headers.default = new Header({ children: part(section.header, 'header') })
  if (section.footer) footers.default = new Footer({ children: part(section.footer, 'footer') })
  if (section.firstPage) {
    headers.first = new Header({ children: part(section.firstPage.header ?? [], 'header') })
    footers.first = new Footer({ children: part(section.firstPage.footer ?? [], 'footer') })
  }
  const children = writeBlocks(section.body, context)
  if (!children.length || !(children[children.length - 1] instanceof Paragraph)) {
    // Word wants a paragraph to close a section; a table cannot be last.
    children.push(new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }))
  }
  const numbers = section.pageNumbers
  return {
    properties: {
      page: {
        size: {
          // docx takes the portrait size and turns it for a landscape orientation.
          width: twips(Math.min(page.width, page.height)),
          height: twips(Math.max(page.width, page.height)),
          orientation: page.orientation === 'landscape' ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
        },
        margin: {
          top: twips(page.margins.top),
          right: twips(page.margins.right),
          bottom: twips(page.margins.bottom),
          left: twips(page.margins.left),
          header: twips(page.margins.header),
          footer: twips(page.margins.footer),
        },
        ...(numbers
          ? {
              pageNumbers: {
                ...(numbers.start !== undefined ? { start: numbers.start } : {}),
                ...(numbers.format ? { formatType: numbers.format } : {}),
              },
            }
          : {}),
      },
      ...(section.lineNumbers ? { lineNumbers: lineNumbering(section.lineNumbers) } : {}),
      ...(section.firstPage ? { titlePage: true } : {}),
      ...(section.page?.verticalAlign ? { verticalAlign: SECTION_ALIGN[section.page.verticalAlign] } : {}),
    },
    ...(Object.keys(headers).length ? { headers } : {}),
    ...(Object.keys(footers).length ? { footers } : {}),
    children,
  }
}
