import { fromSymbolFont } from '../ream/core/metafile/symbol-fonts'
import { poAttr, poChildren, poFirstChild, poIs, poTag, poText, poVal, type PoNode } from '../ream/core/po-helpers'
import { dateOf } from './dates'
import { isSameFormat, PLAIN, readFormat, readFormatRevision, type CharacterStyles } from './formatting'
import { serializeXmlTree } from './package'
import {
  OBJECT_CHARACTER,
  type ReviewLoss,
  type ReviewMark,
  type ReviewParagraph,
  type ReviewPiece,
  type ReviewPlace,
  type ReviewPosition,
  type Revision,
  type RevisionKind,
} from './types'

export type ParagraphStyle = { readonly name: string; readonly outlineLevel?: number; readonly numbering?: PoNode; readonly basedOn?: string }

export type ReadContext = {
  readonly characterStyles: CharacterStyles
  readonly paragraphStyles: ReadonlyMap<string, ParagraphStyle>
  readonly isOrderedList: (numberingId: string, level: number) => boolean
  readonly linkTarget: (relationshipId: string) => string | undefined
  readonly losses: ReviewLoss[]
  /** Told where each character lives in the tree, for a caller that changes it. */
  readonly onLeaf?: (leaf: ReviewLeaf) => void
  readonly onParagraph?: (node: PoNode, index: number) => void
}

/** An element and the list it sits in. */
export type TreeStep = { readonly list: PoNode[]; readonly node: PoNode }

/** One stretch of a paragraph's text and the node that holds it. */
export type ReviewLeaf = {
  readonly start: number
  readonly length: number
  /** From the paragraph's own list down to the run or equation. */
  readonly steps: readonly TreeStep[]
  /** The part inside the run; undefined for an equation. */
  readonly child?: PoNode
}

export type CommentRange = { start?: ReviewPosition; end?: ReviewPosition; reference?: ReviewPosition }

export type ReadBody = {
  readonly paragraphs: ReviewParagraph[]
  readonly commentRanges: Map<string, CommentRange>
}

type OpenParagraph = {
  index: number
  offset: number
  pieces: ReviewPiece[]
  marks: { name: string; start: number; end?: number }[]
  markEnds: { name: string; offset: number }[]
}

const REVISION_TAGS: Readonly<Record<string, RevisionKind>> = {
  'w:ins': 'insert',
  'w:del': 'delete',
  'w:moveFrom': 'moveFrom',
  'w:moveTo': 'moveTo',
}

const readRevision = (node: PoNode, move?: string): Revision => {
  const author = poAttr(node, 'author')?.trim()
  const date = dateOf(node)
  return {
    kind: REVISION_TAGS[poTag(node) ?? ''] ?? 'insert',
    id: poAttr(node, 'id') ?? '',
    ...(author === undefined || author.length === 0 ? {} : { author }),
    ...(date === undefined ? {} : { date }),
    ...(move === undefined ? {} : { move }),
  }
}

const isSameRevision = (first: Revision, second: Revision): boolean =>
  first.kind === second.kind && first.id === second.id && first.author === second.author && first.date === second.date && first.move === second.move

const canJoin = (first: ReviewPiece, second: ReviewPiece): boolean =>
  first.kind === 'text' &&
  second.kind === 'text' &&
  first.link === second.link &&
  isSameFormat(first.format, second.format) &&
  JSON.stringify(first.formatRevision) === JSON.stringify(second.formatRevision) &&
  first.revisions.length === second.revisions.length &&
  first.revisions.every((revision, index) => isSameRevision(revision, second.revisions[index]!))

/** The equation without its changes: with `isFinal`, as it reads once they are accepted. */
const mathVersion = (nodes: readonly PoNode[], isFinal: boolean): PoNode[] =>
  nodes.flatMap((node): PoNode[] => {
    const tag = poTag(node)
    if (tag === undefined) return [node]
    if (tag === 'w:ins' || tag === 'w:moveTo') return isFinal ? mathVersion(poChildren(node), isFinal) : []
    if (tag === 'w:del' || tag === 'w:moveFrom') return isFinal ? [] : mathVersion(poChildren(node), isFinal)
    return [{ ...node, [tag]: mathVersion(poChildren(node), isFinal) }]
  })

const mathRevisions = (nodes: readonly PoNode[]): Revision[] =>
  nodes.flatMap((node) => [...(REVISION_TAGS[poTag(node) ?? ''] === undefined ? [] : [readRevision(node)]), ...mathRevisions(poChildren(node))])

const plainText = (nodes: readonly PoNode[]): string =>
  nodes
    .map((node) => {
      if (poIs(node, 'w:t')) return poText(node)
      if (poIs(node, 'w:tab')) return ' '
      return `${plainText(poChildren(node))}${poIs(node, 'w:p') ? ' ' : ''}`
    })
    .join('')

const LINK_FIELD = /^\s*HYPERLINK\s+(?!\\l)"([^"]+)"/i

export const readBody = (blocks: readonly PoNode[], context: ReadContext): ReadBody => {
  const paragraphs: ReviewParagraph[] = []
  const commentRanges = new Map<string, CommentRange>()
  // A bookmark or comment that starts between two paragraphs belongs to the next.
  let waiting: ((paragraph: OpenParagraph) => void)[] = []
  const startedAt = new Map<string, { name: string; paragraph: OpenParagraph; mark: { name: string; start: number; end?: number } }>()
  let last: OpenParagraph | undefined
  let tableCount = 0
  const moves: { from?: string; to?: string } = {}

  const rangeOf = (id: string): CommentRange => {
    const range = commentRanges.get(id) ?? {}
    commentRanges.set(id, range)
    return range
  }

  const readMarker = (node: PoNode, paragraph: OpenParagraph | undefined): boolean => {
    const tag = poTag(node)
    const id = poAttr(node, 'id') ?? ''
    const place = (action: (at: OpenParagraph) => void) => {
      if (paragraph === undefined) waiting.push(action)
      else action(paragraph)
    }
    switch (tag) {
      case 'w:bookmarkStart': {
        const name = poAttr(node, 'name')
        if (name !== undefined) {
          place((at) => {
            const mark: { name: string; start: number; end?: number } = { name, start: at.offset }
            at.marks.push(mark)
            startedAt.set(id, { name, paragraph: at, mark })
          })
        }
        return true
      }
      case 'w:bookmarkEnd': {
        // Between two paragraphs, a mark ends with the one before.
        const at = paragraph ?? last
        const close = (target: OpenParagraph) => {
          const started = startedAt.get(id)
          if (started === undefined) return
          startedAt.delete(id)
          if (started.paragraph === target) started.mark.end = target.offset
          else target.markEnds.push({ name: started.name, offset: target.offset })
        }
        if (at === undefined || (paragraph === undefined && !startedAt.has(id))) waiting.push(close)
        else close(at)
        return true
      }
      case 'w:commentRangeStart':
        place((at) => {
          rangeOf(id).start = { paragraph: at.index, offset: at.offset }
        })
        return true
      case 'w:commentRangeEnd': {
        const at = paragraph ?? last
        if (at !== undefined) rangeOf(id).end = { paragraph: at.index, offset: at.offset }
        return true
      }
      case 'w:moveFromRangeStart':
        moves.from = poAttr(node, 'name') ?? id
        return true
      case 'w:moveToRangeStart':
        moves.to = poAttr(node, 'name') ?? id
        return true
      case 'w:moveFromRangeEnd':
        delete moves.from
        return true
      case 'w:moveToRangeEnd':
        delete moves.to
        return true
      default:
        return false
    }
  }

  const revisionOf = (node: PoNode): Revision =>
    readRevision(node, poIs(node, 'w:moveFrom') ? moves.from : poIs(node, 'w:moveTo') ? moves.to : undefined)

  const readParagraph = (node: PoNode, place: ReviewPlace, outer: readonly Revision[]) => {
    const properties = poFirstChild(node, 'w:pPr')
    const open: OpenParagraph = { index: paragraphs.length, offset: 0, pieces: [], marks: [], markEnds: [] }
    const held = waiting
    waiting = []
    held.forEach((action) => action(open))
    last = open
    context.onParagraph?.(node, open.index)

    const push = (piece: ReviewPiece, steps: readonly TreeStep[], child?: PoNode) => {
      if (piece.text.length === 0) return
      context.onLeaf?.({ start: open.offset, length: piece.text.length, steps, ...(child === undefined ? {} : { child }) })
      const previous = open.pieces.at(-1)
      if (previous !== undefined && canJoin(previous, piece)) {
        open.pieces[open.pieces.length - 1] = { ...previous, text: previous.text + piece.text }
      } else open.pieces.push(piece)
      open.offset += piece.text.length
    }
    const fields: { instruction: string; isResult: boolean }[] = []
    const fieldLink = (): string | undefined =>
      fields.map(({ instruction, isResult }) => (isResult ? LINK_FIELD.exec(instruction)?.[1] : undefined)).find((link) => link !== undefined)

    const readRun = (run: PoNode, revisions: readonly Revision[], link: string | undefined, steps: readonly TreeStep[]) => {
      const runProperties = poFirstChild(run, 'w:rPr')
      const format = readFormat(runProperties, context.characterStyles)
      const formatRevision = readFormatRevision(runProperties, context.characterStyles)
      const base = () => {
        const target = link ?? fieldLink()
        return {
          format,
          revisions,
          ...(target === undefined ? {} : { link: target }),
          ...(formatRevision === undefined ? {} : { formatRevision }),
        }
      }
      const visit = (child: PoNode) => {
        const pushText = (text: string) => {
          if (fields.length === 0 || fields.every(({ isResult }) => isResult)) push({ kind: 'text', text, ...base() }, steps, child)
        }
        const pushObject = (kind: 'picture' | 'object', label: string | undefined) =>
          push({ kind, text: OBJECT_CHARACTER, ...base(), ...(label === undefined || label.length === 0 ? {} : { label }) }, steps, child)
        const tag = poTag(child)
        switch (tag) {
          case 'w:t':
          case 'w:delText':
            pushText(poText(child).replace(/\r?\n/g, ' '))
            break
          case 'w:tab':
          case 'w:ptab':
            pushText('\t')
            break
          case 'w:br':
            // A page or column break is layout, not text.
            if (!['page', 'column'].includes(poAttr(child, 'type') ?? '')) pushText('\n')
            break
          case 'w:cr':
            pushText('\n')
            break
          case 'w:noBreakHyphen':
            pushText('\u2011')
            break
          case 'w:sym': {
            const code = Number.parseInt(poAttr(child, 'char') ?? '', 16)
            if (Number.isFinite(code) && code > 0 && code <= 0x10ffff) pushText(fromSymbolFont(String.fromCodePoint(code), poAttr(child, 'font')))
            break
          }
          case 'w:fldChar': {
            const type = poAttr(child, 'fldCharType')
            if (type === 'begin') fields.push({ instruction: '', isResult: false })
            else if (type === 'separate') {
              const field = fields.at(-1)
              if (field !== undefined) field.isResult = true
            } else if (type === 'end') fields.pop()
            break
          }
          case 'w:instrText':
          case 'w:delInstrText': {
            const field = fields.at(-1)
            if (field !== undefined) field.instruction += poText(child)
            break
          }
          case 'w:footnoteReference':
          case 'w:endnoteReference':
            push({
              kind: 'note',
              text: OBJECT_CHARACTER,
              ...base(),
              noteId: poAttr(child, 'id') ?? '',
              noteKind: tag === 'w:footnoteReference' ? 'footnote' : 'endnote',
            }, steps, child)
            break
          case 'w:commentReference':
            rangeOf(poAttr(child, 'id') ?? '').reference = { paragraph: open.index, offset: open.offset }
            break
          case 'w:drawing':
          case 'w:pict': {
            const boxes = findAll(child, 'w:txbxContent')
            for (const box of boxes) {
              const text = plainText(poChildren(box)).trim()
              if (text.length > 0) context.losses.push({ kind: 'textBox', text })
            }
            const properties = findAll(child, 'wp:docPr')[0]
            const isPicture = findAll(child, 'pic:pic').length > 0 || findAll(child, 'v:imagedata').length > 0
            pushObject(isPicture ? 'picture' : 'object', poAttr(properties, 'descr') ?? poAttr(properties, 'name'))
            break
          }
          case 'w:object':
            pushObject('object', 'embedded object')
            break
          case 'mc:AlternateContent': {
            const choice = poFirstChild(child, 'mc:Choice') ?? poFirstChild(child, 'mc:Fallback')
            poChildren(choice).forEach(visit)
            break
          }
          default:
            break
        }
      }
      poChildren(run).forEach(visit)
    }

    const readInline = (parent: PoNode | undefined, revisions: readonly Revision[], link: string | undefined, above: readonly TreeStep[]) => {
      const list = poChildren(parent) as PoNode[]
      for (const child of list) {
        const steps = [...above, { list, node: child }]
        if (readMarker(child, open)) continue
        const tag = poTag(child)
        switch (tag) {
          case 'w:r':
            readRun(child, revisions, link, steps)
            break
          case 'w:ins':
          case 'w:del':
          case 'w:moveFrom':
          case 'w:moveTo':
            readInline(child, [...revisions, revisionOf(child)], link, steps)
            break
          case 'w:hyperlink':
            readInline(child, revisions, context.linkTarget(poAttr(child, 'id') ?? '') ?? link, steps)
            break
          case 'w:fldSimple':
            readInline(child, revisions, LINK_FIELD.exec(poAttr(child, 'instr') ?? '')?.[1] ?? link, steps)
            break
          case 'w:sdt':
            readInline(poFirstChild(child, 'w:sdtContent'), revisions, link, steps)
            break
          case 'mc:AlternateContent':
            readInline(poFirstChild(child, 'mc:Choice') ?? poFirstChild(child, 'mc:Fallback'), revisions, link, steps)
            break
          case 'w:smartTag':
          case 'w:customXml':
          case 'w:dir':
          case 'w:bdo':
          case 'm:oMathPara':
            readInline(child, revisions, link, steps)
            break
          case 'm:oMath': {
            const inside = mathRevisions(poChildren(child))
            push({
              kind: 'math',
              text: OBJECT_CHARACTER,
              format: PLAIN,
              revisions,
              math: serializeXmlTree(mathVersion(poChildren(child), true)),
              ...(inside.length === 0
                ? {}
                : { mathBefore: serializeXmlTree(mathVersion(poChildren(child), false)), mathRevisions: inside }),
            }, steps)
            break
          }
          default:
            break
        }
      }
    }
    readInline(node, outer, undefined, [])

    const styleId = poVal(poFirstChild(properties, 'w:pStyle'))
    const style = styleId === undefined ? undefined : context.paragraphStyles.get(styleId)
    const outline = Number(poVal(poFirstChild(properties, 'w:outlineLvl')) ?? style?.outlineLevel ?? 9)
    const numbering = poFirstChild(properties, 'w:numPr') ?? style?.numbering
    const numberingId = poVal(poFirstChild(numbering, 'w:numId'))
    const level = Number(poVal(poFirstChild(numbering, 'w:ilvl')) ?? 0)
    const breakProperties = poFirstChild(properties, 'w:rPr')
    const change = poFirstChild(properties, 'w:pPrChange')
    const changeAuthor = poAttr(change, 'author')
    const changeDate = dateOf(change)
    paragraphs.push({
      index: open.index,
      place,
      ...(styleId === undefined ? {} : { styleId }),
      ...(style === undefined ? {} : { styleName: style.name }),
      ...(outline >= 0 && outline < 9 ? { headingLevel: outline + 1 } : {}),
      ...(numberingId === undefined || numberingId === '0' ? {} : { list: { level, ordered: context.isOrderedList(numberingId, level) } }),
      pieces: open.pieces,
      // The same objects: an end that comes in a later paragraph is reported there.
      marks: open.marks as ReviewMark[],
      markEnds: open.markEnds,
      breakRevisions: [
        ...outer,
        ...poChildren(breakProperties)
          .filter((child) => REVISION_TAGS[poTag(child) ?? ''] !== undefined)
          .map(revisionOf),
      ],
      ...(change === undefined
        ? {}
        : {
            formatRevision: {
              id: poAttr(change, 'id') ?? '',
              ...(changeAuthor === undefined ? {} : { author: changeAuthor }),
              ...(changeDate === undefined ? {} : { date: changeDate }),
            },
          }),
    })
  }

  const readTable = (table: PoNode, outer: readonly Revision[]) => {
    const number = tableCount
    tableCount += 1
    let row = 0
    const readRows = (nodes: readonly PoNode[]) => {
      for (const node of nodes) {
        if (readMarker(node, undefined)) continue
        if (poIs(node, 'w:sdt')) readRows(poChildren(poFirstChild(node, 'w:sdtContent')))
        else if (poIs(node, 'w:customXml')) readRows(poChildren(node))
        if (!poIs(node, 'w:tr')) continue
        const rowProperties = poFirstChild(node, 'w:trPr')
        const change = poFirstChild(rowProperties, 'w:ins') ?? poFirstChild(rowProperties, 'w:del')
        const rowRevision = change === undefined ? undefined : readRevision(change)
        let column = Number(poVal(poFirstChild(rowProperties, 'w:gridBefore')) ?? 0)
        const readCells = (cells: readonly PoNode[]) => {
          for (const cell of cells) {
            if (readMarker(cell, undefined)) continue
            if (poIs(cell, 'w:sdt')) readCells(poChildren(poFirstChild(cell, 'w:sdtContent')))
            else if (poIs(cell, 'w:customXml')) readCells(poChildren(cell))
            if (!poIs(cell, 'w:tc')) continue
            const span = Number(poVal(poFirstChild(poFirstChild(cell, 'w:tcPr'), 'w:gridSpan')) ?? 1)
            readBlocks(poChildren(cell), { kind: 'cell', table: number, row, column, ...(rowRevision === undefined ? {} : { rowRevision }) }, outer)
            column += Number.isFinite(span) && span > 0 ? span : 1
          }
        }
        readCells(poChildren(node))
        row += 1
      }
    }
    readRows(poChildren(table))
  }

  const readBlocks = (nodes: readonly PoNode[], place: ReviewPlace, outer: readonly Revision[]) => {
    for (const node of nodes) {
      if (readMarker(node, undefined)) continue
      const tag = poTag(node)
      switch (tag) {
        case 'w:p':
          readParagraph(node, place, outer)
          break
        case 'w:tbl':
          readTable(node, outer)
          break
        case 'w:sdt':
          readBlocks(poChildren(poFirstChild(node, 'w:sdtContent')), place, outer)
          break
        case 'w:customXml':
          readBlocks(poChildren(node), place, outer)
          break
        case 'w:ins':
        case 'w:del':
        case 'w:moveFrom':
        case 'w:moveTo':
          readBlocks(poChildren(node), place, [...outer, revisionOf(node)])
          break
        case 'mc:AlternateContent':
          readBlocks(poChildren(poFirstChild(node, 'mc:Choice') ?? poFirstChild(node, 'mc:Fallback')), place, outer)
          break
        case 'w:altChunk':
          context.losses.push({ kind: 'embeddedDocument', text: 'Another document is embedded here. Its text is not read.' })
          break
        case 'w:sectPr': {
          const change = poFirstChild(node, 'w:sectPrChange')
          const author = poAttr(change, 'author')
          if (change !== undefined) context.losses.push({ kind: 'layout', text: 'Page layout changed', ...(author === undefined ? {} : { author }) })
          break
        }
        default:
          break
      }
    }
  }
  readBlocks(blocks, { kind: 'body' }, [])

  // What was still waiting when the text ended belongs to its last paragraph.
  const end = last
  if (end !== undefined) waiting.forEach((action) => action(end))
  return { paragraphs, commentRanges }
}

export function findAll(node: PoNode | undefined, tag: string): PoNode[] {
  return poChildren(node).flatMap((child) => [...(poIs(child, tag) ? [child] : []), ...findAll(child, tag)])
}

export const readPlainText = plainText
