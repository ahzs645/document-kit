import type { ReviewParagraph, ReviewPiece } from './types'

/** Taken out by a tracked change: not in the text once everything is accepted. */
export const isRemoved = ({ revisions }: Pick<ReviewPiece, 'revisions'>): boolean =>
  revisions.some(({ kind }) => kind === 'delete' || kind === 'moveFrom')

/** Put in by a tracked change: not in the text the reviewer started from. */
export const isAdded = ({ revisions }: Pick<ReviewPiece, 'revisions'>): boolean =>
  revisions.some(({ kind }) => kind === 'insert' || kind === 'moveTo')

export const originalText = ({ pieces }: Pick<ReviewParagraph, 'pieces'>): string =>
  pieces
    .filter((piece) => !isAdded(piece))
    .map(({ text }) => text)
    .join('')

export const acceptedText = ({ pieces }: Pick<ReviewParagraph, 'pieces'>): string =>
  pieces
    .filter((piece) => !isRemoved(piece))
    .map(({ text }) => text)
    .join('')
