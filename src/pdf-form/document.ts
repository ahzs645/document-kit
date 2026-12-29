/**
 * A Word document that looks like the PDF form: each page is a picture of the PDF's page, with a text frame over every
 * field. It is an ordinary kit document, so `document-kit/docx` writes it and `document-kit/layout` prints it.
 */
import type { Block, Document, ImageData, RichText, Section, TextStyle } from '../model/types'
import { document, floatingImage, frame, paragraph, section, text } from '../model/builders'
import { isRichText } from '../model/inline'
import { standardFace, standardWidth } from '../ream/pdf-reader/standard-widths'
import type { PdfForm, PdfFormField } from './read'

/**
 * What goes in a field: `true` ticks a check box or radio button; text goes in any field; rich text goes in run by run,
 * so a template engine's tags stay whole in runs of their own.
 */
export type PdfFormAnswer = string | boolean | RichText

export interface PdfFormDocumentOptions {
  /** The document's title in its properties. */
  title?: string
  /** The font of the answers; Arial by default. */
  font?: string
  /** What a ticked box holds; `X` by default. */
  tick?: string
  /** Draw a light outline round every field, so that blanks are easy to find in Word. Off by default. */
  outline?: boolean
}

/** An answer that is not in the document as given, or that may not be readable there. Show these to the person. */
export interface PdfFormIssue {
  /**
   * - `overflow`: longer than its box. A one-line box cuts it off; a box of several lines grows over what is below it.
   *   Measured with the font's standard widths, so an answer that only just fits can be named too.
   * - `tooLong`: more characters than the field takes (`maxLength`).
   * - `hidden`: the PDF does not show the field, so the answer is left out.
   * - `unknownField`: no field has this id, so the answer is left out.
   */
  kind: 'overflow' | 'tooLong' | 'hidden' | 'unknownField'
  /** The key the answer was given under. */
  id: string
  /** The field's name; absent for `unknownField`. */
  name?: string
  message: string
}

export interface PdfFormDocument {
  document: Document
  /** Empty when every answer is in the document and fits. */
  issues: PdfFormIssue[]
}

const FONT = 'Arial'
/** Text starts this far in from a field's left and right edges, points. */
const INSET = 1.1
/** Nothing smaller than this can be clicked or read, points. */
const LEAST_TEXT_BOX = 6
const LEAST_TICK_BOX = 4
const OUTLINE = { style: 'single', width: 0.25, color: '9CC3FF', space: 0 } as const

/** What the Word document needs of a form: its pages and its fields. */
export type PdfFormLayout = Pick<PdfForm, 'pages' | 'fields'>

/**
 * Find the answers that would not be in the Word document as given, or not be readable there, without making it: to warn
 * while a form is being filled in. {@link pdfFormDocument} finds the same ones.
 */
export function pdfFormIssues(
  form: PdfFormLayout,
  answers: Readonly<Record<string, PdfFormAnswer | null | undefined>>,
  options: Pick<PdfFormDocumentOptions, 'font'> = {},
): PdfFormIssue[] {
  const issues: PdfFormIssue[] = []
  const font = options.font ?? FONT
  const ids = new Set(form.fields.map((field) => field.id))
  for (const [id, answer] of Object.entries(answers)) {
    if (!ids.has(id) && !isBlank(answer)) issues.push({ kind: 'unknownField', id, message: `The form has no field "${id}": its answer is left out.` })
  }
  for (const field of [...form.fields].sort((a, b) => a.page - b.page)) {
    const answer = answers[field.id]
    if (isBlank(answer)) continue
    if (field.hidden) issues.push({ kind: 'hidden', id: field.id, name: field.name, message: `"${field.name}" is not shown on the form: its answer is left out.` })
    else if (!isButton(field) && typeof answer === 'string') issues.push(...misfits(field, textBox(field, answer, font)))
  }
  return issues
}

/**
 * Build the Word overlay of a PDF form.
 *
 * @param form     The form, as `readPdfForm` reads it.
 * @param pictures A picture of each page, in order, drawn by the caller (the kit draws no PDF pages); null leaves that
 *                 page white. Draw them without the form's own answers, or those print under the ones given here.
 * @param answers  By field id. A field without one gets an empty frame to type in; an unticked box gets none.
 */
export function pdfFormDocument(
  form: PdfFormLayout,
  pictures: readonly (ImageData | null)[],
  answers: Readonly<Record<string, PdfFormAnswer | null | undefined>> = {},
  options: PdfFormDocumentOptions = {},
): PdfFormDocument {
  if (pictures.length !== form.pages.length) {
    throw new Error(`document-kit: the form has ${form.pages.length} pages and ${pictures.length} page pictures were given`)
  }
  const settings = { font: options.font ?? FONT, tick: options.tick ?? 'X', outline: options.outline ?? false }
  const sections = form.pages.map((page, index): Section => {
    const body: Block[] = []
    const picture = pictures[index]
    if (picture) body.push(floatingImage(picture, 'page', { alt: '' }))
    for (const field of form.fields) {
      if (field.page !== index) continue
      if (field.hidden) continue
      const answer = answers[field.id]
      const block = isButton(field) ? tickFrame(field, answer, settings) : textFrame(field, answer, settings)
      if (block) body.push(block)
    }
    // The page's own text, empty: without it the page would hold nothing but frames.
    body.push(paragraph('', { spacing: { before: 0, after: 0 } }))
    return section(body, {
      page: {
        paper: { width: Math.min(page.width, page.height), height: Math.max(page.width, page.height) },
        orientation: page.width > page.height ? 'landscape' : 'portrait',
        margins: { top: 0, right: 0, bottom: 0, left: 0, header: 0, footer: 0 },
      },
      header: [],
      footer: [],
    })
  })
  return {
    document: document(sections, options.title ? { metadata: { title: options.title } } : {}),
    issues: pdfFormIssues(form, answers, settings),
  }
}

type Settings = Required<Pick<PdfFormDocumentOptions, 'font' | 'tick' | 'outline'>>

const isButton = (field: PdfFormField): boolean => field.kind === 'checkbox' || field.kind === 'radio'
const isBlank = (answer: PdfFormAnswer | null | undefined): boolean =>
  answer === undefined || answer === null || answer === false || answer === '' || (Array.isArray(answer) && answer.length === 0)
const between = (n: number, least: number, most: number): number => Math.max(least, Math.min(most, n))

function tickFrame(field: PdfFormField, answer: PdfFormAnswer | null | undefined, settings: Settings): Block | null {
  if (isBlank(answer) && !settings.outline) return null
  const content = answer === true ? text(settings.tick, { bold: true }) : richText(answer)
  const height = Math.max(field.height, LEAST_TICK_BOX)
  return frame(
    [
      paragraph(content, {
        align: 'center',
        spacing: { before: 0, after: 0, line: { exact: height } },
        text: { font: settings.font, size: between(Math.round(field.height * 0.95), 6, 16) },
        ...outlined(settings),
      }),
    ],
    { x: field.x, y: field.y, width: Math.max(field.width, LEAST_TICK_BOX), height },
    { wrap: 'none', heightRule: 'exact' },
  )
}

function textFrame(field: PdfFormField, answer: PdfFormAnswer | null | undefined, settings: Settings): Block {
  if (answer === true) throw new Error(`document-kit: "${field.name}" (${field.id}) is a ${field.kind} field: its answer is text, not true`)
  const { content, width, height, multiline, style } = textBox(field, answer, settings.font)
  return frame(
    [
      paragraph(content, {
        align: field.align ?? 'left',
        spacing: { before: 0, after: 0, line: multiline ? 1 : { exact: height } },
        text: style,
        ...outlined(settings),
      }),
    ],
    { x: field.x + INSET, y: field.y, width, height },
    { wrap: 'none', heightRule: multiline ? 'atLeast' : 'exact' },
  )
}

interface TextBox {
  content: RichText
  width: number
  height: number
  multiline: boolean
  style: TextStyle
}

/** A field's answer, and the box and size of type it is set in. */
function textBox(field: PdfFormField, answer: PdfFormAnswer | null | undefined, font: string): TextBox {
  const multiline = field.multiline === true
  return {
    // A one-line field has no lines to break: a second one would be cut off with the box.
    content: typeof answer === 'string' && !multiline ? answer.replace(/\s*[\r\n]+\s*/g, ' ') : richText(answer),
    width: Math.max(field.width - INSET * 2, LEAST_TEXT_BOX),
    height: Math.max(field.height, LEAST_TEXT_BOX),
    multiline,
    style: { font, size: between(Math.round(field.height * 0.72), 7, 11) },
  }
}

const richText = (answer: PdfFormAnswer | null | undefined): RichText => (isRichText(answer) ? answer : '')
const outlined = (settings: Settings) => (settings.outline ? { borders: { top: OUTLINE, bottom: OUTLINE, left: OUTLINE, right: OUTLINE } } : {})

/* ------------------------------------------------------------------ does it fit */

function misfits(field: PdfFormField, box: TextBox): PdfFormIssue[] {
  if (typeof box.content !== 'string') return []
  const issues: PdfFormIssue[] = []
  const given = { id: field.id, name: field.name }
  const length = [...box.content].length
  if (field.maxLength !== undefined && length > field.maxLength) {
    issues.push({ kind: 'tooLong', ...given, message: `"${field.name}" takes ${field.maxLength} characters and its answer has ${length}.` })
  }
  const lines = linesNeeded(box.content, box)
  if (lines === undefined) return issues
  const fits = box.multiline ? lines * (box.style.size ?? 0) * 1.15 <= box.height + 0.5 : lines <= 1
  if (!fits) {
    issues.push({
      kind: 'overflow',
      ...given,
      message: box.multiline
        ? `The answer to "${field.name}" is longer than its box and may run over what is below it.`
        : `The answer to "${field.name}" is longer than its box and may be cut off.`,
    })
  }
  return issues
}

/** How many lines the text takes in the box, or undefined for a font whose widths are not known here. */
function linesNeeded(text: string, box: TextBox): number | undefined {
  const face = standardFace(box.style.font ?? '')
  if (!face) return undefined
  const size = box.style.size ?? 0
  // A character the tables do not have is taken as an em wide: better a needless warning than none.
  const measure = (s: string) => [...s].reduce((sum, c) => sum + (standardWidth(face, -1, c) ?? 1000), 0) * (size / 1000)
  const space = measure(' ')
  let lines = 0
  for (const line of text.split(/\r\n|\r|\n/)) {
    lines += 1
    let used = 0
    for (const word of line.split(' ')) {
      const width = measure(word)
      if (used > 0 && used + space + width > box.width) {
        lines += 1
        used = 0
      }
      // A word wider than the box is broken where the box ends.
      if (width > box.width) lines += Math.ceil(width / box.width) - 1
      used = width > box.width ? width % box.width : used + (used > 0 ? space : 0) + width
    }
  }
  return lines
}
