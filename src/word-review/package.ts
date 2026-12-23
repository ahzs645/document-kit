// A Word file opened to be read or changed in place: every part is kept as it
// was unless a caller asks for its tree and puts it back. The engine's reader
// (../ream/word) turns a file into a page layout and takes tracked changes as
// final; a review needs the opposite, so this folder works on the package
// itself, with the engine's own package reader, limits and XML rules.

import { XMLParser } from 'fast-xml-parser'
import { strToU8, zipSync, type Zippable } from 'fflate'
import { OpcPackage, isOoxmlRel, relsPathFor, type Relationship } from '../ream/core/opc'
import { resolveInternalEntities } from '../ream/core/opc/xml-entities'
import { poChildren, poIs, poTag, type PoNode } from '../ream/core/po-helpers'

export type XmlTree = PoNode[]

const MIB = 1024 * 1024
// Far above any manuscript, and low enough that a hostile file is refused
// before it fills the page's memory.
const LIMITS = { maxArchiveBytes: 200 * MIB, maxEntryBytes: 128 * MIB, maxTotalBytes: 384 * MIB, maxEntries: 10_000 }
const MAX_XML_BYTES = 64 * MIB

export class WordFileError extends Error {
  constructor(
    readonly code: 'NOT_WORD' | 'TOO_LARGE' | 'DAMAGED' | 'PROTECTED',
    message: string,
  ) {
    super(message)
    this.name = 'WordFileError'
  }
}

const parser = new XMLParser({
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  maxNestedTags: 1000,
})

const decoder = new TextDecoder('utf-8')

/** Characters XML 1.0 has no way to write. */
// eslint-disable-next-line no-control-regex
const NOT_XML = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g

export const escapeXml = (value: string): string =>
  value.replace(NOT_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

const escapeAttribute = (value: string): string =>
  escapeXml(value).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;')

export const parseXmlTree = (xml: string): XmlTree => parser.parse(resolveInternalEntities(xml)) as XmlTree

const attributesOf = (node: PoNode): Record<string, unknown> => (node[':@'] as Record<string, unknown> | undefined) ?? {}

export const serializeXmlTree = (tree: readonly PoNode[]): string => {
  let output = ''
  const write = (nodes: readonly PoNode[]) => {
    for (const node of nodes) {
      if ('#text' in node) {
        output += escapeXml(String(node['#text']))
        continue
      }
      const tag = poTag(node)
      if (tag === undefined) continue
      const attributes = Object.entries(attributesOf(node))
        .map(([name, value]) => ` ${name.replace(/^@_/, '')}="${escapeAttribute(String(value))}"`)
        .join('')
      if (tag.startsWith('?')) {
        output += `<${tag}${attributes}?>`
        continue
      }
      const children = poChildren(node)
      if (children.length === 0) output += `<${tag}${attributes}/>`
      else {
        output += `<${tag}${attributes}>`
        write(children)
        output += `</${tag}>`
      }
    }
  }
  write(tree)
  return output
}

export const element = (tag: string, attributes: Record<string, string> = {}, children: PoNode[] = []): PoNode => {
  const entries = Object.entries(attributes)
  return {
    [tag]: children,
    ...(entries.length > 0 ? { ':@': Object.fromEntries(entries.map(([name, value]) => [`@_${name}`, value])) } : {}),
  }
}

export const textNode = (text: string): PoNode => ({ '#text': text })

/** The live list of an element's children: a change to it changes the tree. */
export const childList = (node: PoNode): PoNode[] => poChildren(node) as PoNode[]

export const setAttribute = (node: PoNode, name: string, value: string): void => {
  node[':@'] = { ...attributesOf(node), [`@_${name}`]: value }
}

export type WordPackage = {
  readonly documentPath: string
  has(path: string): boolean
  paths(): string[]
  /** Undefined when the part is not there. The tree is parsed afresh each time. */
  tree(path: string): XmlTree | undefined
  text(path: string): string | undefined
  bytes(path: string): Uint8Array | undefined
  relationships(path: string): readonly Relationship[]
  /** The part a relationship of the main document with this short type name points at. */
  related(name: string): string | undefined
  write(path: string, content: string | XmlTree): void
  /** Adds a part, its content type and its relationship, or replaces its text. */
  addPart(options: { path: string; from: string; contentType: string; relationshipType: string; content: string }): void
  save(): Uint8Array
}

const CONTENT_TYPES = '[Content_Types].xml'
const RELATIONSHIPS_NAMESPACE = 'http://schemas.openxmlformats.org/package/2006/relationships'

const openPackage = (bytes: Uint8Array): OpcPackage => {
  try {
    return OpcPackage.open(bytes, LIMITS)
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error)
    if (/OLE compound/.test(reason)) {
      throw new WordFileError('PROTECTED', 'This file has a password, or is an old .doc file. Save it as a .docx file without a password.')
    }
    if (/too large|zip-bomb/.test(reason)) throw new WordFileError('TOO_LARGE', 'This file unpacks to far more than a paper can hold, so it was not opened.')
    if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new WordFileError('NOT_WORD', 'This is not a Word file (.docx).')
    throw new WordFileError('DAMAGED', 'This Word file is damaged and cannot be opened. Ask for it again, or open it in Word and save a new copy.')
  }
}

export const openWordPackage = (input: Uint8Array): WordPackage => {
  const source = openPackage(input)
  const changed = new Map<string, Uint8Array>()
  let documentPath: string
  try {
    documentPath = source.getMainDocumentPath()
  } catch {
    throw new WordFileError('NOT_WORD', 'This is not a Word file (.docx).')
  }
  const bytes = (path: string): Uint8Array | undefined => changed.get(path) ?? source.getPart(path)
  const text = (path: string): string | undefined => {
    const data = bytes(path)
    if (data === undefined) return undefined
    if (data.length > MAX_XML_BYTES) throw new WordFileError('TOO_LARGE', 'The text of this file is far larger than a paper, so it was not opened.')
    return decoder.decode(data)
  }
  const tree = (path: string): XmlTree | undefined => {
    const xml = text(path)
    if (xml === undefined) return undefined
    try {
      return parseXmlTree(xml)
    } catch {
      throw new WordFileError('DAMAGED', 'Part of this Word file is damaged and cannot be read. Open it in Word and save a new copy.')
    }
  }
  if (bytes(documentPath) === undefined) throw new WordFileError('NOT_WORD', 'This is not a Word file (.docx).')

  const relationships = (path: string): readonly Relationship[] => {
    try {
      return source.getPartRelationships(path)
    } catch {
      return []
    }
  }

  const write = (path: string, content: string | XmlTree) => {
    changed.set(path, strToU8(typeof content === 'string' ? content : serializeXmlTree(content)))
  }

  const addOnce = (path: string, rootTag: string, isThere: (node: PoNode) => boolean, added: PoNode, fallback: string) => {
    const parsed = tree(path) ?? parseXmlTree(fallback)
    const root = parsed.find((node) => poTag(node)?.split(':').pop() === rootTag)
    if (root === undefined) throw new WordFileError('DAMAGED', `This Word file is damaged: ${path} cannot be read.`)
    if (childList(root).some(isThere)) return
    childList(root).push(added)
    write(path, parsed)
  }

  const attribute = (node: PoNode, name: string): string => String(attributesOf(node)[`@_${name}`] ?? '')

  return {
    documentPath,
    has: (path) => bytes(path) !== undefined,
    paths: () => [...new Set([...source.listParts(), ...changed.keys()])],
    tree,
    text,
    bytes,
    relationships,
    related: (name) => {
      const relationship = relationships(documentPath).find(({ type }) => isOoxmlRel(type, name) || type.endsWith(`/${name}`))
      if (relationship === undefined) return undefined
      const target = relationship.target
      const directory = documentPath.slice(0, documentPath.lastIndexOf('/') + 1)
      return target.startsWith('/') ? target.slice(1) : `${directory}${target.replace(/^\.\//, '')}`
    },
    write,
    addPart: ({ path, from, contentType, relationshipType, content }) => {
      write(path, content)
      const partName = `/${path}`
      addOnce(
        CONTENT_TYPES,
        'Types',
        (node) => poIs(node, 'Override') && attribute(node, 'PartName').toLowerCase() === partName.toLowerCase(),
        element('Override', { PartName: partName, ContentType: contentType }),
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
      )
      const relationshipsPath = from === '' ? '_rels/.rels' : relsPathFor(from)
      const taken = new Set([...(text(relationshipsPath) ?? '').matchAll(/\bId="([^"]*)"/g)].map((match) => match[1]))
      let index = taken.size + 1
      while (taken.has(`rId${index}`)) index += 1
      const directory = from.slice(0, from.lastIndexOf('/') + 1)
      addOnce(
        relationshipsPath,
        'Relationships',
        (node) => attribute(node, 'Type') === relationshipType,
        element('Relationship', {
          Id: `rId${index}`,
          Type: relationshipType,
          Target: directory.length > 0 && path.startsWith(directory) ? path.slice(directory.length) : from === '' ? path : `/${path}`,
        }),
        `<Relationships xmlns="${RELATIONSHIPS_NAMESPACE}"/>`,
      )
    },
    save: () => {
      const files: Zippable = {}
      // One fixed time, so the same input gives the same file.
      const mtime = new Date(1980, 0, 1, 0, 0, 0)
      for (const path of new Set([CONTENT_TYPES, ...source.listParts(), ...changed.keys()])) {
        const data = bytes(path)
        if (data !== undefined) files[path] = [data, { mtime }]
      }
      return zipSync(files)
    },
  }
}
