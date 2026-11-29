/**
 * document-kit: the block model, a document as data before it is laid out. Writers live in their own entries:
 * `document-kit/docx` (Word), `/html` (a print-styled page), `/layout` (PDF and page pictures), `/template` (Word
 * templates), `/recipe` (reports from JSON), `/xlsx` (Excel workbooks built from data, with formulas, styles,
 * validations, protection, pictures and charts) and `/ream` (the layout engine).
 */
export * from './model/index'
