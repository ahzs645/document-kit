// What a reviewed Word file says, before anything is accepted: the text as it
// was, the text as it is, who changed what, and every comment with its place.

export type RevisionKind = 'insert' | 'delete' | 'moveFrom' | 'moveTo'

export type Revision = {
  readonly kind: RevisionKind
  readonly id: string
  readonly author?: string
  readonly date?: string
  /** Joins the two ends of one move. */
  readonly move?: string
}

/** Formatting that carries meaning in running text. */
export type ReviewFormat = {
  readonly bold: boolean
  readonly italic: boolean
  readonly script?: 'superscript' | 'subscript'
}

export type FormatRevision = {
  readonly id: string
  readonly author?: string
  readonly date?: string
  readonly before: ReviewFormat
  /** What changed, in words: `bold`, `font`, `size`, `colour`. */
  readonly changed: readonly string[]
}

/** One stretch of a paragraph with one look and one fate. */
export type ReviewPiece = {
  readonly kind: 'text' | 'math' | 'picture' | 'object' | 'note'
  /** The characters; one U+FFFC for anything that is not text. */
  readonly text: string
  readonly format: ReviewFormat
  readonly link?: string
  /** Outermost first. Empty for text nobody touched with tracking on. */
  readonly revisions: readonly Revision[]
  readonly formatRevision?: FormatRevision
  /** The equation as OMML: as it is now, and as it was when it has changes inside. */
  readonly math?: string
  readonly mathBefore?: string
  readonly mathRevisions?: readonly Revision[]
  /** Id of the footnote or endnote behind a `note`. */
  readonly noteId?: string
  readonly noteKind?: 'footnote' | 'endnote'
  /** Name or description of a picture or object. */
  readonly label?: string
}

/** A bookmark or its end, at a character of the paragraph's full text. */
export type ReviewMark = { readonly name: string; readonly start: number; readonly end?: number }

export type ReviewPlace =
  | { readonly kind: 'body' }
  | { readonly kind: 'cell'; readonly table: number; readonly row: number; readonly column: number; readonly rowRevision?: Revision }

export type ReviewParagraph = {
  readonly index: number
  readonly place: ReviewPlace
  readonly styleId?: string
  readonly styleName?: string
  /** 1 to 9 for a heading. */
  readonly headingLevel?: number
  readonly list?: { readonly level: number; readonly ordered: boolean }
  /** All pieces in reading order, deleted ones included. Offsets count these. */
  readonly pieces: readonly ReviewPiece[]
  /** Bookmarks that start here. `end` is missing when they end elsewhere. */
  readonly marks: readonly ReviewMark[]
  /** Names of bookmarks that end here but started in an earlier paragraph. */
  readonly markEnds: readonly { readonly name: string; readonly offset: number }[]
  /** Changes to the paragraph's own end: a break that was added or taken away. */
  readonly breakRevisions: readonly Revision[]
  readonly formatRevision?: { readonly id: string; readonly author?: string; readonly date?: string }
}

export type ReviewPosition = { readonly paragraph: number; readonly offset: number }

export type ReviewComment = {
  readonly id: string
  readonly author?: string
  readonly initials?: string
  /** As written in the file: the reviewer's own clock, often with a `Z` it does not mean. */
  readonly date?: string
  readonly text: string
  readonly parentId?: string
  readonly resolved: boolean
  /** Undefined when the file does not say where the comment belongs. */
  readonly range?: { readonly start: ReviewPosition; readonly end: ReviewPosition }
}

export type ReviewNote = {
  readonly id: string
  readonly kind: 'footnote' | 'endnote'
  readonly text: string
}

/** Something in the file that is not part of the paragraphs, so a caller can say so. */
export type ReviewLoss = {
  readonly kind: 'textBox' | 'embeddedDocument' | 'headerFooter' | 'layout' | 'unreadable'
  readonly text: string
  readonly author?: string
}

export type WordReview = {
  readonly paragraphs: readonly ReviewParagraph[]
  readonly comments: readonly ReviewComment[]
  readonly notes: readonly ReviewNote[]
  readonly losses: readonly ReviewLoss[]
  /** Custom document properties, as text. */
  readonly properties: Readonly<Record<string, string>>
  readonly application?: string
  readonly lastModifiedBy?: string
  readonly modified?: string
}

export const OBJECT_CHARACTER = '\uFFFC'
