// Changes to a finished Word file, in place: marks, comments and tracked
// changes at a paragraph and a character, counted the way readWordReview
// counts them. Everything else in the file stays as it was.

import { poAttr, poChildren, poFirstChild, poIs, poIsLocal, poTag, type PoNode } from '../ream/core/po-helpers'
import { validDate } from './dates'
import { childList, element, openWordPackage, parseXmlTree, setAttribute, textNode, WordFileError, type XmlTree } from './package'
import { findAll, readBody, type ReviewLeaf, type TreeStep } from './paragraphs'
import { readContextOf } from './read'
import type { ReviewFormat, ReviewParagraph, ReviewPosition } from './types'

export type NewBookmark = { readonly name: string; readonly start: ReviewPosition; readonly end: ReviewPosition }

export type NewComment = {
  /** The caller's own name for it, to point replies at. */
  readonly key: string
  readonly parentKey?: string
  readonly author: string
  readonly initials?: string
  /** `2026-01-31T09:30:00Z`. Word shows it as written, without moving it between time zones. Left out when it is no date. */
  readonly date?: string
  /** One paragraph a line. */
  readonly text: string
  readonly resolved?: boolean
  readonly range: { readonly start: ReviewPosition; readonly end: ReviewPosition }
}

export type RevisionStamp = { readonly author: string; readonly date?: string }

export type NewText = {
  readonly text: string
  readonly format?: Partial<ReviewFormat>
}

export type WordEditor = {
  /** The paragraphs as they are now. Read again after a change that moved offsets. */
  paragraphs(): readonly ReviewParagraph[]
  addBookmarks(bookmarks: readonly NewBookmark[]): void
  addComments(comments: readonly NewComment[]): void
  setProperties(properties: Readonly<Record<string, string>>): void
  /**
   * Tracked: the text stays in the file, struck through, until it is accepted.
   * Work from the end of a paragraph to its start when making several changes.
   */
  deleteText(paragraph: number, start: number, end: number, stamp: RevisionStamp): void
  /** Tracked. The new text takes the look of the text before it unless told otherwise. */
  insertText(paragraph: number, offset: number, text: readonly NewText[], stamp: RevisionStamp): void
  /** Tracked: the whole paragraph with its break. */
  deleteParagraph(paragraph: number, stamp: RevisionStamp): void
  /** Tracked: a new paragraph with the look of the one it follows. Later paragraphs move up by one. */
  insertParagraphAfter(paragraph: number, text: readonly NewText[], stamp: RevisionStamp): void
  save(): Uint8Array
}

const NAMESPACES = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
}
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const WORDPROCESSING = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const PROPERTY_SET = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}'
const EMPTY_COMMENTS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${NAMESPACES.w}" xmlns:w14="${NAMESPACES.w14}" xmlns:mc="${NAMESPACES.mc}" mc:Ignorable="w14"/>`
const EMPTY_EXTENDED = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="${NAMESPACES.w15}" xmlns:mc="${NAMESPACES.mc}" mc:Ignorable="w15"/>`
const EMPTY_PEOPLE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:people xmlns:w15="${NAMESPACES.w15}" xmlns:mc="${NAMESPACES.mc}" mc:Ignorable="w15"/>`
const EMPTY_PROPERTIES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"/>'

const REVISION_TAGS = new Set(['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'])

const copyNode = (node: PoNode): PoNode => structuredClone(node)

const textChildren = (text: string): PoNode[] =>
  text.split(/([\t\n])/).flatMap((part): PoNode[] => {
    if (part === '') return []
    if (part === '\t') return [element('w:tab')]
    if (part === '\n') return [element('w:br')]
    return [element('w:t', { 'xml:space': 'preserve' }, [textNode(part)])]
  })

export const openWordEditor = (bytes: Uint8Array): WordEditor => {
  const file = openWordPackage(bytes)
  const context = readContextOf(file)
  const tree = file.tree(file.documentPath)
  const body = poFirstChild(tree?.find((node) => poIsLocal(node, 'document')), 'w:body')
  if (tree === undefined || body === undefined) throw new WordFileError('NOT_WORD', 'This Word file has no text.')

  const read = () => {
    const nodes: PoNode[] = []
    const { paragraphs } = readBody(poChildren(body), { ...context, losses: [], onParagraph: (node) => nodes.push(node) })
    return { paragraphs, nodes }
  }
  let paragraphs: readonly ReviewParagraph[] | undefined
  // Only a paragraph that comes in changes which node is which.
  let nodes: readonly PoNode[] = read().nodes

  const paragraphNode = (index: number): PoNode => {
    const node = nodes[index]
    if (node === undefined) throw new RangeError(`There is no paragraph ${index}`)
    return node
  }

  const leavesOf = (paragraph: PoNode): ReviewLeaf[] => {
    const leaves: ReviewLeaf[] = []
    readBody([paragraph], { ...context, losses: [], onLeaf: (leaf) => leaves.push(leaf) })
    return leaves
  }

  let highestId = 0
  const visitIds = (nodes: readonly PoNode[]) => {
    for (const node of nodes) {
      const id = Number(poTag(node)?.startsWith('w:') ? poAttr(node, 'id') : undefined)
      if (Number.isSafeInteger(id) && id > highestId) highestId = id
      visitIds(poChildren(node))
    }
  }
  visitIds(tree)
  const nextId = (): string => {
    highestId += 1
    return String(highestId)
  }

  /** Cuts the run that holds this character in two, so something can go between. */
  const cutAt = (paragraph: PoNode, offset: number): ReviewLeaf[] => {
    const leaves = leavesOf(paragraph)
    const leaf = leaves.find(({ start, length }) => start < offset && offset < start + length)
    const next = leaves.find(({ start }) => start === offset)
    const previous = leaves.find(({ start, length }) => start + length === offset)
    const holder = leaf ?? (next !== undefined && previous !== undefined && next.steps.at(-1)?.node === previous.steps.at(-1)?.node ? next : undefined)
    const step = holder?.steps.at(-1)
    if (holder?.child === undefined || step === undefined) return leaves
    const children = childList(step.node)
    const at = children.indexOf(holder.child)
    if (at < 0) return leaves
    const tail = children.splice(leaf === undefined ? at : at + 1)
    if (leaf !== undefined) {
      const tag = poTag(holder.child) ?? 'w:t'
      const text = childList(holder.child)
        .map((node) => String(node['#text'] ?? ''))
        .join('')
      const cut = offset - leaf.start
      children[at] = element(tag, { 'xml:space': 'preserve' }, [textNode(text.slice(0, cut))])
      tail.unshift(element(tag, { 'xml:space': 'preserve' }, [textNode(text.slice(cut))]))
    }
    const properties = poFirstChild(step.node, 'w:rPr')
    step.list.splice(step.list.indexOf(step.node) + 1, 0, element('w:r', {}, [...(properties === undefined ? [] : [copyNode(properties)]), ...tail]))
    return leavesOf(paragraph)
  }

  type Spot = { list: PoNode[]; index: number; steps: readonly TreeStep[] }

  /** Where a new element goes so that it stands before (or after) this character. */
  const spotAt = (paragraph: PoNode, offset: number, side: 'before' | 'after'): Spot => {
    const leaves = cutAt(paragraph, offset)
    const next = leaves.find(({ start }) => start >= offset)
    const previous = leaves.filter(({ start, length }) => start + length <= offset).at(-1)
    const chosen = side === 'before' ? (next ?? previous) : (previous ?? next)
    const step = chosen?.steps.at(-1)
    if (chosen === undefined || step === undefined) return { list: childList(paragraph), index: childList(paragraph).length, steps: [] }
    return { list: step.list, index: step.list.indexOf(step.node) + (chosen === previous ? 1 : 0), steps: chosen.steps.slice(0, -1) }
  }

  const insertAt = ({ list, index }: Spot, nodes: PoNode[]) => list.splice(index, 0, ...nodes)

  /** A spot outside any tracked change, which is cut in two when needed. */
  const outsideRevisions = (spot: Spot): Spot => {
    const depth = spot.steps.findIndex(({ node }) => REVISION_TAGS.has(poTag(node) ?? ''))
    if (depth < 0) return spot
    let { list, index } = spot
    for (const step of spot.steps.slice(depth).reverse()) {
      const at = step.list.indexOf(step.node)
      const tag = poTag(step.node) ?? ''
      const tail = list.splice(index)
      if (tail.length > 0) step.list.splice(at + 1, 0, { ...step.node, [tag]: tail })
      if (list.length === 0) step.list.splice(at, 1)
      index = at + (list.length === 0 ? 0 : 1)
      list = step.list
    }
    return { list, index, steps: spot.steps.slice(0, depth) }
  }

  const dateAttribute = (value: string | undefined): Record<string, string> => {
    const date = validDate(value)
    return date === undefined ? {} : { 'w:date': date }
  }

  const revisionElement = (tag: string, stamp: RevisionStamp, children: PoNode[] = []): PoNode =>
    element(tag, { 'w:id': nextId(), 'w:author': stamp.author, ...dateAttribute(stamp.date) }, children)

  const markBreak = (paragraph: PoNode, tag: 'w:ins' | 'w:del', stamp: RevisionStamp) => {
    const children = childList(paragraph)
    let properties = poFirstChild(paragraph, 'w:pPr')
    if (properties === undefined) {
      properties = element('w:pPr')
      children.unshift(properties)
    }
    let runProperties = poFirstChild(properties, 'w:rPr')
    if (runProperties === undefined) {
      runProperties = element('w:rPr')
      const list = childList(properties)
      const at = list.findIndex((node) => poIs(node, 'w:sectPr') || poIs(node, 'w:pPrChange'))
      list.splice(at < 0 ? list.length : at, 0, runProperties)
    }
    childList(runProperties).unshift(revisionElement(tag, stamp))
  }

  const runsOf = (text: readonly NewText[], look: PoNode | undefined): PoNode[] =>
    text
      .filter((part) => part.text.length > 0)
      .map(({ text: content, format }) => {
        const properties = childList(look === undefined ? element('w:rPr') : copyNode(look)).filter(
          (node) => !REVISION_TAGS.has(poTag(node) ?? '') && !poIs(node, 'w:rPrChange'),
        )
        const set = (tag: string, value: PoNode | undefined) => {
          const at = properties.findIndex((node) => poIs(node, tag))
          if (at >= 0) properties.splice(at, 1)
          if (value !== undefined) properties.push(value)
        }
        if (format?.bold !== undefined) set('w:b', format.bold ? element('w:b') : undefined)
        if (format?.italic !== undefined) set('w:i', format.italic ? element('w:i') : undefined)
        if (format !== undefined && 'script' in format) {
          set('w:vertAlign', format.script === undefined ? undefined : element('w:vertAlign', { 'w:val': format.script }))
        }
        properties.sort((first, second) => propertyOrder(first) - propertyOrder(second))
        return element('w:r', {}, [...(properties.length === 0 ? [] : [element('w:rPr', {}, properties)]), ...textChildren(content)])
      })

  const deleteText = (index: number, start: number, end: number, stamp: RevisionStamp) => {
    if (end <= start) return
    const paragraph = paragraphNode(index)
    cutAt(paragraph, start)
    cutAt(paragraph, end)
    const wrapped = new Set<PoNode>()
    let open: { list: PoNode[]; wrapper: PoNode } | undefined
    for (const leaf of leavesOf(paragraph)) {
      if (leaf.start < start || leaf.start + leaf.length > end) continue
      const step = leaf.steps.at(-1)
      if (step === undefined || wrapped.has(step.node)) continue
      if (leaf.steps.some(({ node }) => poIs(node, 'w:del') || poIs(node, 'w:moveFrom'))) continue
      wrapped.add(step.node)
      for (const child of childList(step.node)) {
        for (const [from, to] of [
          ['w:t', 'w:delText'],
          ['w:instrText', 'w:delInstrText'],
        ] as const) {
          if (!poIs(child, from)) continue
          child[to] = child[from]
          delete child[from]
          setAttribute(child, 'xml:space', 'preserve')
        }
      }
      const at = step.list.indexOf(step.node)
      // Runs that stand side by side are one deletion, as Word writes it.
      if (open !== undefined && open.list === step.list && step.list[at - 1] === open.wrapper) {
        step.list.splice(at, 1)
        childList(open.wrapper).push(step.node)
      } else {
        const wrapper = revisionElement('w:del', stamp, [step.node])
        step.list[at] = wrapper
        open = { list: step.list, wrapper }
      }
    }
    paragraphs = undefined
  }

  return {
    paragraphs: () => (paragraphs ??= read().paragraphs),
    addBookmarks: (bookmarks) => {
      for (const { name, start, end } of bookmarks) {
        const id = nextId()
        const startNode = element('w:bookmarkStart', { 'w:id': id, 'w:name': name })
        const endNode = element('w:bookmarkEnd', { 'w:id': id })
        const from = paragraphNode(start.paragraph)
        const isEmpty = start.paragraph === end.paragraph && start.offset === end.offset
        const first = spotAt(from, start.offset, 'before')
        insertAt(first, isEmpty ? [startNode, endNode] : [startNode])
        if (!isEmpty) insertAt(spotAt(paragraphNode(end.paragraph), end.offset, 'after'), [endNode])
      }
      paragraphs = undefined
    },
    addComments: (comments) => {
      if (comments.length === 0) return
      const commentsPath = file.related('comments') ?? 'word/comments.xml'
      const extendedPath = file.related('commentsExtended') ?? 'word/commentsExtended.xml'
      const peoplePath = file.related('people') ?? 'word/people.xml'
      const open = (path: string, empty: string, name: string): { tree: XmlTree; root: PoNode } => {
        const part = file.tree(path) ?? parseXmlTree(empty)
        const root = part.find((node) => poIsLocal(node, name))
        if (root === undefined) throw new WordFileError('DAMAGED', 'The comments in this Word file are damaged.')
        return { tree: part, root }
      }
      const list = open(commentsPath, EMPTY_COMMENTS, 'comments')
      const extended = open(extendedPath, EMPTY_EXTENDED, 'commentsEx')
      const people = open(peoplePath, EMPTY_PEOPLE, 'people')
      setAttribute(list.root, 'xmlns:w14', NAMESPACES.w14)
      let highestComment = Math.max(-1, ...poChildren(list.root).map((node) => Number(poAttr(node, 'id') ?? -1)))
      const takenParagraphs = new Set(findAll(list.root, 'w:p').map((node) => String((node[':@'] as Record<string, unknown> | undefined)?.['@_w14:paraId'] ?? '')))
      const known = new Set(poChildren(people.root).map((node) => String((node[':@'] as Record<string, unknown> | undefined)?.['@_w15:author'] ?? '')))
      const keys = new Map(comments.map((comment) => [comment.key, comment]))
      const rootKey = (comment: NewComment): string | undefined => {
        // Word shows one level of replies: a reply to a reply hangs on the first comment.
        let key = comment.parentKey
        const seen = new Set<string>()
        while (key !== undefined && !seen.has(key)) {
          seen.add(key)
          const above = keys.get(key)?.parentKey
          if (above === undefined || !keys.has(above)) return keys.has(key) ? key : undefined
          key = above
        }
        return undefined
      }
      const paragraphIds = new Map<string, string>()
      for (const [index, comment] of comments.entries()) {
        let candidate = index + 1
        const format = () => (0x5e000000 + candidate).toString(16).toUpperCase().padStart(8, '0')
        while (takenParagraphs.has(format())) candidate += 1
        takenParagraphs.add(format())
        paragraphIds.set(comment.key, format())
      }
      const ordered = comments.flatMap((comment) =>
        rootKey(comment) === undefined ? [comment, ...comments.filter((reply) => reply !== comment && rootKey(reply) === comment.key)] : [],
      )
      const ends: Array<() => void> = []
      for (const comment of ordered) {
        highestComment += 1
        const id = String(highestComment)
        const paragraphId = paragraphIds.get(comment.key) ?? ''
        const lines = comment.text.split(/\r?\n/)
        childList(list.root).push(
          element(
            'w:comment',
            {
              'w:id': id,
              'w:author': comment.author,
              ...dateAttribute(comment.date),
              'w:initials': comment.initials ?? initialsOf(comment.author),
            },
            lines.map((line, index) =>
              element('w:p', index === lines.length - 1 ? { 'w14:paraId': paragraphId } : {}, [
                ...(index === 0 ? [element('w:r', {}, [element('w:annotationRef')])] : []),
                ...(line.length === 0 ? [] : [element('w:r', {}, textChildren(line))]),
              ]),
            ),
          ),
        )
        const parent = rootKey(comment)
        childList(extended.root).push(
          element('w15:commentEx', {
            'w15:paraId': paragraphId,
            ...(parent === undefined ? {} : { 'w15:paraIdParent': paragraphIds.get(parent) ?? '' }),
            'w15:done': comment.resolved === true ? '1' : '0',
          }),
        )
        if (!known.has(comment.author)) {
          known.add(comment.author)
          childList(people.root).push(
            element('w15:person', { 'w15:author': comment.author }, [element('w15:presenceInfo', { 'w15:providerId': 'None', 'w15:userId': comment.author })]),
          )
        }
        const { start, end } = (parent === undefined ? comment : keys.get(parent)!).range
        const reference = element('w:r', {}, [element('w:commentReference', { 'w:id': id })])
        const rangeStart = element('w:commentRangeStart', { 'w:id': id })
        const rangeEnd = element('w:commentRangeEnd', { 'w:id': id })
        const from = paragraphNode(start.paragraph)
        if (start.paragraph === end.paragraph && start.offset === end.offset) {
          ends.push(() => insertAt(outsideRevisions(spotAt(from, start.offset, 'after')), [rangeStart, rangeEnd, reference]))
        } else {
          insertAt(spotAt(from, start.offset, 'before'), [rangeStart])
          ends.push(() => insertAt(outsideRevisions(spotAt(paragraphNode(end.paragraph), end.offset, 'after')), [rangeEnd, reference]))
        }
      }
      // Each goes right behind the text, so the last one first: a comment ends before its replies, as in Word.
      for (const addEnd of ends.reverse()) addEnd()
      const add = (path: string, content: XmlTree, contentType: string, relationshipType: string) => {
        file.addPart({ path, from: file.documentPath, contentType, relationshipType, content: '' })
        file.write(path, content)
      }
      add(commentsPath, list.tree, `${WORDPROCESSING}.comments+xml`, `${OFFICE}/comments`)
      add(extendedPath, extended.tree, `${WORDPROCESSING}.commentsExtended+xml`, 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended')
      add(peoplePath, people.tree, `${WORDPROCESSING}.people+xml`, 'http://schemas.microsoft.com/office/2011/relationships/people')
      paragraphs = undefined
    },
    setProperties: (properties) => {
      const path = 'docProps/custom.xml'
      const part = file.tree(path) ?? parseXmlTree(EMPTY_PROPERTIES)
      const root = part.find((node) => poIsLocal(node, 'Properties'))
      if (root === undefined) throw new WordFileError('DAMAGED', 'The properties of this Word file are damaged.')
      const list = childList(root)
      let highest = Math.max(1, ...list.map((node) => Number(poAttr(node, 'pid') ?? 1)))
      for (const [name, value] of Object.entries(properties)) {
        const at = list.findIndex((node) => poAttr(node, 'name') === name)
        if (at >= 0) list.splice(at, 1)
        highest += 1
        list.push(element('property', { fmtid: PROPERTY_SET, pid: String(highest), name }, [element('vt:lpwstr', {}, [textNode(value)])]))
      }
      setAttribute(root, 'xmlns:vt', 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes')
      file.addPart({
        path,
        from: '',
        contentType: 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
        relationshipType: `${OFFICE}/custom-properties`,
        content: '',
      })
      file.write(path, part)
    },
    deleteText,
    insertText: (index, offset, text, stamp) => {
      const paragraph = paragraphNode(index)
      const spot = outsideRevisions(spotAt(paragraph, offset, 'after'))
      const leaves = leavesOf(paragraph)
      const near = leaves.filter(({ start, length }) => start + length <= offset).at(-1) ?? leaves[0]
      const runs = runsOf(text, poFirstChild(near?.steps.at(-1)?.node, 'w:rPr') ?? poFirstChild(poFirstChild(paragraph, 'w:pPr'), 'w:rPr'))
      if (runs.length > 0) insertAt(spot, [revisionElement('w:ins', stamp, runs)])
      paragraphs = undefined
    },
    deleteParagraph: (index, stamp) => {
      const paragraph = paragraphNode(index)
      deleteText(index, 0, leavesOf(paragraph).reduce((end, leaf) => Math.max(end, leaf.start + leaf.length), 0), stamp)
      markBreak(paragraph, 'w:del', stamp)
      paragraphs = undefined
    },
    insertParagraphAfter: (index, text, stamp) => {
      const paragraph = paragraphNode(index)
      const list = listHolding(childList(body), paragraph)
      const properties = poFirstChild(paragraph, 'w:pPr')
      const look = leavesOf(paragraph).at(0)?.steps.at(-1)?.node
      const kept = childList(properties === undefined ? element('w:pPr') : copyNode(properties)).filter(
        // A section break or an earlier change belongs to the paragraph it was on.
        (node) => !poIs(node, 'w:sectPr') && !poIs(node, 'w:pPrChange') && !poIs(node, 'w:rPr'),
      )
      const added = element('w:p', {}, [
        ...(kept.length === 0 ? [] : [element('w:pPr', {}, kept)]),
        ...(text.some((part) => part.text.length > 0) ? [revisionElement('w:ins', stamp, runsOf(text, poFirstChild(look, 'w:rPr')))] : []),
      ])
      markBreak(added, 'w:ins', stamp)
      list.splice(list.indexOf(paragraph) + 1, 0, added)
      nodes = read().nodes
      paragraphs = undefined
    },
    save: () => {
      file.write(file.documentPath, tree)
      return file.save()
    },
  }
}

const initialsOf = (author: string): string =>
  author
    .split(/[\s,]+/)
    .map((part) => part.charAt(0).toUpperCase())
    .join('')
    .slice(0, 4)

/** The order the format's schema wants inside `w:rPr`; Word refuses some files without it. */
const PROPERTY_ORDER = [
  'w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline', 'w:shadow', 'w:emboss',
  'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs',
  'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish',
  'w:oMath',
]
const propertyOrder = (node: PoNode): number => {
  const at = PROPERTY_ORDER.indexOf(poTag(node) ?? '')
  return at < 0 ? PROPERTY_ORDER.length : at
}

const listHolding = (list: PoNode[], target: PoNode): PoNode[] => {
  if (list.includes(target)) return list
  for (const node of list) {
    const found = listHolding(childList(node), target)
    if (found.length > 0 && found.includes(target)) return found
  }
  return []
}
