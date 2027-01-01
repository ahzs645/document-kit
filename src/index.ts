/**
 * document-kit: the block model, a document as data before it is laid out. Writers live in their own entries:
 * `document-kit/docx` (Word), `/html` (a print-styled page), `/layout` (PDF and page pictures), `/template` (Word
 * templates), `/recipe` (reports from JSON), `/xlsx` (Excel workbooks built from data, with formulas, styles,
 * validations, protection, pictures and charts) and `/ream` (the layout engine).
 */
export * from './model/index'
export { fontCharacters, type FontCharacters } from './model/fonts'

/** Share an in-flight resource with all callers. Keep successful results and allow a retry after a rejection. */
export function lazyResource<T>(load: () => Promise<T>): () => Promise<T> {
  let pending: Promise<T> | undefined
  return () => pending ??= Promise.resolve().then(load).catch(error => {
    pending = undefined
    throw error
  })
}
