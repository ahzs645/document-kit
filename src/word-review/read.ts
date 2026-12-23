import { parseCommentsExtended } from '../ream/word/document-parser'
import { parseCoreProperties } from '../ream/core/opc'
import { poAttr, poAttrLocal, poChildren, poChildrenWith, poFirstChild, poIs, poIsLocal, poTag, poText, poVal, type PoNode } from '../ream/core/po-helpers'
import { dateOf } from './dates'
import { readCharacterStyles } from './formatting'
import { openWordPackage, type WordPackage } from './package'
import { findAll, readBody, readPlainText, type CommentRange, type ParagraphStyle, type ReadContext } from './paragraphs'
import type { ReviewComment, ReviewLoss, ReviewNote, ReviewPiece, WordReview } from './types'

const rootOf = (file: WordPackage, path: string | undefined, name: string): PoNode | undefined =>
  path === undefined ? undefined : file.tree(path)?.find((node) => poIsLocal(node, name))

const readParagraphStyles = (root: PoNode | undefined): ReadonlyMap<string, ParagraphStyle> => {
  const own = new Map<string, ParagraphStyle>()
  for (const style of poChildrenWith(root, 'w:style')) {
    const id = poAttr(style, 'styleId')
    if (id === undefined || (poAttr(style, 'type') ?? 'paragraph') !== 'paragraph') continue
    const properties = poFirstChild(style, 'w:pPr')
    const outline = poVal(poFirstChild(properties, 'w:outlineLvl'))
    const numbering = poFirstChild(properties, 'w:numPr')
    const basedOn = poVal(poFirstChild(style, 'w:basedOn'))
    const name = poVal(poFirstChild(style, 'w:name')) ?? id
    // LibreOffice and hand-made files name a heading without its level.
    const named = /^heading ([1-9])$/i.exec(name)?.[1]
    own.set(id, {
      name,
      ...(outline !== undefined ? { outlineLevel: Number(outline) } : named !== undefined ? { outlineLevel: Number(named) - 1 } : {}),
      ...(numbering === undefined ? {} : { numbering }),
      ...(basedOn === undefined ? {} : { basedOn }),
    })
  }
  const resolved = new Map<string, ParagraphStyle>()
  for (const [id, style] of own) {
    let current: ParagraphStyle | undefined = style
    let merged = style
    const seen = new Set([id])
    while (current?.basedOn !== undefined && !seen.has(current.basedOn)) {
      seen.add(current.basedOn)
      current = own.get(current.basedOn)
      if (current !== undefined) merged = { ...current, ...merged, name: style.name }
    }
    resolved.set(id, merged)
  }
  return resolved
}

const readNumbering = (root: PoNode | undefined): ReadContext['isOrderedList'] => {
  const levels = new Map<string, PoNode>()
  for (const abstract of poChildrenWith(root, 'w:abstractNum')) {
    const id = poAttr(abstract, 'abstractNumId') ?? ''
    for (const level of poChildrenWith(abstract, 'w:lvl')) levels.set(`${id}/${poAttr(level, 'ilvl') ?? '0'}`, level)
  }
  const abstractOf = new Map(poChildrenWith(root, 'w:num').map((node) => [poAttr(node, 'numId') ?? '', poVal(poFirstChild(node, 'w:abstractNumId')) ?? '']))
  return (numberingId, level) => {
    const format = poVal(poFirstChild(levels.get(`${abstractOf.get(numberingId) ?? ''}/${level}`), 'w:numFmt'))
    return format !== undefined && format !== 'bullet' && format !== 'none'
  }
}

/** The text of a comment or note, one line a paragraph, as it reads now. */
const finalText = (nodes: readonly PoNode[], context: ReadContext): string =>
  readBody(nodes, { ...context, losses: [] })
    .paragraphs.map(({ pieces }) =>
      pieces
        .filter(({ revisions }) => !revisions.some(({ kind }) => kind === 'delete' || kind === 'moveFrom'))
        .map((piece: ReviewPiece) => (piece.kind === 'text' ? piece.text : piece.kind === 'math' ? mathText(piece.math ?? '') : ''))
        .join(''),
    )
    .join('\n')
    .trim()

const mathText = (math: string): string => [...math.matchAll(/<m:t(?:\s[^>]*)?>([^<]*)<\/m:t>/g)].map((match) => match[1]).join('')

const readComments = (file: WordPackage, ranges: ReadonlyMap<string, CommentRange>, context: ReadContext): ReviewComment[] => {
  const nodes = poChildren(rootOf(file, file.related('comments'), 'comments')).filter((node) => poIs(node, 'w:comment'))
  const extendedPath = file.related('commentsExtended')
  const extendedBytes = extendedPath === undefined ? undefined : file.bytes(extendedPath)
  const extensions = extendedBytes === undefined ? new Map<string, never>() : parseCommentsExtended(extendedBytes)
  const idByParagraph = new Map<string, string>()
  const paragraphOf = new Map<string, string>()
  for (const node of nodes) {
    const id = poAttr(node, 'id') ?? ''
    // Word names the last paragraph; other writers name the first.
    for (const paragraph of findAll(node, 'w:p')) {
      const paragraphId = poAttrLocal(paragraph, 'paraId')
      if (paragraphId === undefined) continue
      idByParagraph.set(paragraphId, id)
      if (paragraphOf.get(id) === undefined || extensions.has(paragraphId)) paragraphOf.set(id, paragraphId)
    }
  }
  const comments = nodes.map((node): ReviewComment => {
    const id = poAttr(node, 'id') ?? ''
    const extension = extensions.get(paragraphOf.get(id) ?? '') as { paraIdParent?: string; done: boolean } | undefined
    const parentId = extension?.paraIdParent === undefined ? undefined : idByParagraph.get(extension.paraIdParent)
    const range = ranges.get(id)
    const start = range?.start ?? range?.reference
    const end = range?.end ?? range?.reference ?? range?.start
    const author = poAttr(node, 'author')?.trim()
    const initials = poAttr(node, 'initials')?.trim()
    const date = dateOf(node)
    const isInOrder =
      start !== undefined &&
      end !== undefined &&
      (start.paragraph < end.paragraph || (start.paragraph === end.paragraph && start.offset <= end.offset))
    return {
      id,
      ...(author === undefined || author.length === 0 ? {} : { author }),
      ...(initials === undefined || initials.length === 0 ? {} : { initials }),
      ...(date === undefined ? {} : { date }),
      text: finalText(poChildren(node), context),
      ...(parentId === undefined || parentId === id ? {} : { parentId }),
      resolved: extension?.done ?? false,
      ...(start === undefined ? {} : { range: isInOrder ? { start, end } : { start, end: start } }),
    }
  })
  // A reply without a place of its own is where its thread is.
  const byId = new Map(comments.map((comment) => [comment.id, comment]))
  return comments.map((comment) => {
    if (comment.range !== undefined || comment.parentId === undefined) return comment
    const range = byId.get(comment.parentId)?.range
    return range === undefined ? comment : { ...comment, range }
  })
}

const readNotes = (file: WordPackage, context: ReadContext): ReviewNote[] =>
  (['footnote', 'endnote'] as const).flatMap((kind) =>
    poChildren(rootOf(file, file.related(`${kind}s`), `${kind}s`))
      // Word keeps the line above the notes as notes of its own.
      .filter((node) => poIs(node, `w:${kind}`) && (poAttr(node, 'type') ?? 'normal') === 'normal')
      .map((node) => ({ id: poAttr(node, 'id') ?? '', kind, text: finalText(poChildren(node), context) })),
  )

const readProperties = (file: WordPackage): Record<string, string> => {
  const root = file.tree('docProps/custom.xml')?.find((node) => poIsLocal(node, 'Properties'))
  return Object.fromEntries(
    poChildren(root).flatMap((node): [string, string][] => {
      const name = poAttr(node, 'name')
      const value = poChildren(node).find((child) => poTag(child) !== undefined)
      return name === undefined || value === undefined ? [] : [[name, poText(value)]]
    }),
  )
}

const TRACKED = new Set(['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'])

const readMargins = (file: WordPackage): ReviewLoss[] =>
  file.paths().flatMap((path): ReviewLoss[] => {
    if (!/^word\/(?:header|footer|footnotes|endnotes)\d*\.xml$/.test(path)) return []
    const changes = (file.tree(path) ?? []).flatMap((node) => [...TRACKED].flatMap((tag) => findAll(node, tag)))
    return changes.flatMap((node) => {
      const text = readPlainText(
        poChildren(node).map((child) => (poIs(child, 'w:r') ? { 'w:r': poChildren(child).map((part) => (poIs(part, 'w:delText') ? { 'w:t': poChildren(part) } : part)) } : child)),
      ).trim()
      const author = poAttr(node, 'author')
      return text.length === 0
        ? []
        : [{ kind: 'headerFooter' as const, text: `${poIs(node, 'w:del') ? 'Deleted' : 'Added'}: ${text}`, ...(author === undefined ? {} : { author }) }]
    })
  })

export const readContextOf = (file: WordPackage): ReadContext => {
  const styles = rootOf(file, file.related('styles'), 'styles')
  const links = new Map(file.relationships(file.documentPath).map(({ id, target, targetMode }) => [id, targetMode === 'External' ? target : undefined]))
  return {
    characterStyles: readCharacterStyles(styles),
    paragraphStyles: readParagraphStyles(styles),
    isOrderedList: readNumbering(rootOf(file, file.related('numbering'), 'numbering')),
    linkTarget: (id) => links.get(id),
    losses: [],
  }
}

/**
 * Everything a reviewed Word file says, with nothing accepted or left out in
 * silence. Reads files from Word, LibreOffice and other writers.
 *
 * @throws WordFileError with a reason fit to show.
 */
export const readWordReview = (bytes: Uint8Array): WordReview => {
  const file = openWordPackage(bytes)
  const context = readContextOf(file)
  const documentRoot = rootOf(file, file.documentPath, 'document')
  const { paragraphs, commentRanges } = readBody(poChildren(poFirstChild(documentRoot, 'w:body')), context)
  const core = file.bytes('docProps/core.xml')
  const properties = core === undefined ? {} : parseCoreProperties(core)
  const application = poText(poFirstChild(file.tree('docProps/app.xml')?.find((node) => poIsLocal(node, 'Properties')), 'Application'))
  return {
    paragraphs,
    comments: readComments(file, commentRanges, context),
    notes: readNotes(file, context),
    losses: [...context.losses, ...readMargins(file)],
    properties: readProperties(file),
    ...(application.length === 0 ? {} : { application }),
    ...(properties.lastModifiedBy === undefined ? {} : { lastModifiedBy: properties.lastModifiedBy }),
    ...(properties.modified === undefined ? {} : { modified: properties.modified.toISOString() }),
  }
}
