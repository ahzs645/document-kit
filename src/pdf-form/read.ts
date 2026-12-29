/**
 * The fields of a fillable PDF (its AcroForm, ISO 32000-1 §12.7), each with its place on the page as it is shown.
 *
 * It reads the file's objects through the engine's PDF reader and never interprets a page: no content stream, font or
 * picture is read, and nothing is drawn. No DOM, no network.
 */
import { WrongPasswordError } from '../ream/core/crypto/password-error'
import type { PdfDict, PdfValue } from '../ream/pdf/objects'
import { PDF_NULL, PdfName, PdfRef, PdfStream } from '../ream/pdf/objects'
import { displayOf } from '../ream/pdf-reader/display'
import { PdfFile } from '../ream/pdf-reader/document'
import { startsWithPdfHeader, textOf } from '../layout/pdfRead'

/** What a field is. A list box is a `dropdown` too: both choose from {@link PdfFormField.options}. */
export type PdfFormFieldKind = 'text' | 'checkbox' | 'radio' | 'dropdown'

/** One choice of a dropdown or list box. */
export interface PdfFormOption {
  /** What the form stores. */
  value: string
  /** What the person sees; the same as `value` when the form gives one text. */
  label: string
}

/**
 * One control on a page. A field shown in several places (a name repeated on every page, the buttons of one radio
 * group) is several of these with one `name`.
 */
export interface PdfFormField {
  /** Unique in the form: `page:index`, both from 0. */
  id: string
  /** The page it is on, from 0. */
  page: number
  /** The field's full name, its parents' names first (`person.address.city`). */
  name: string
  kind: PdfFormFieldKind
  /** Its box in points from the top-left corner of the page as shown, the page's turn and crop applied. */
  x: number
  y: number
  width: number
  height: number
  readOnly: boolean
  required: boolean
  /** The PDF does not show it: marked hidden or not for viewing, or its box has no size. */
  hidden: boolean
  /** The field's description, which a viewer shows as its tooltip (`/TU`). */
  label?: string

  /** Text: takes several lines. */
  multiline?: boolean
  /** Text: its characters stand in `maxLength` equal boxes. */
  comb?: boolean
  /** Text: the most characters it takes. */
  maxLength?: number
  /** Text and dropdown: how its content is aligned. */
  align?: 'left' | 'center' | 'right'
  /** Text: what the PDF already holds. */
  value?: string

  /** Check box and radio button: what this button stands for when it is on. Absent when the PDF does not say. */
  onValue?: string
  /** Check box and radio button: it is on in the PDF. */
  checked?: boolean

  /** Dropdown: its choices. */
  options?: PdfFormOption[]
  /** Dropdown: the `value` of each choice made in the PDF. */
  selected?: string[]
  /** Dropdown: a list box that takes several choices. */
  multiple?: boolean
}

/** One name in the form's own list of fields, whatever its kind and wherever it is shown. */
export interface PdfFormListing {
  /** The field's full name. Each name is listed once. */
  name: string
  /** `button` is one to press (print, clear); `signature` a digital signature's place. Neither is in {@link PdfForm.fields}. */
  kind: PdfFormFieldKind | 'button' | 'signature'
  readOnly: boolean
  required: boolean
  /**
   * Where it is shown; empty for a field that is on no page. In the order the field lists its controls, which other
   * tools count them by and which need not be the order on the page.
   */
  places: PdfFormPlace[]
}

/** One control of a listed field, as the PDF itself places it. */
export interface PdfFormPlace {
  /** The page it is on, from 0. */
  page: number
  /**
   * Its box as left, bottom, right, top in the page's own coordinates: from the bottom left, before the page's turn and
   * crop. Use it with other tools that read the PDF; a {@link PdfFormField} has the box as the page is shown.
   */
  rect: [number, number, number, number]
  /** The {@link PdfFormField.id} of this control; absent for a button to press and a signature. */
  id?: string
}

/** A page's size in points as it is shown, its turn applied. */
export interface PdfFormPage {
  width: number
  height: number
}

export interface PdfForm {
  pages: PdfFormPage[]
  /** Page by page, in the order each page lists them. Push buttons and signature fields are left out. */
  fields: PdfFormField[]
  /** Every field the form names, in the form's own order; then any a page shows that the form does not list. */
  listed: PdfFormListing[]
}

export interface ReadPdfFormOptions {
  /** The password of an encrypted PDF (its user password); empty by default. */
  password?: string
}

/** Field flags (§12.7.3.1, tables 221, 226, 228) and annotation flags (§12.5.3, table 165), as masks. */
const READ_ONLY = 1 << 0
const REQUIRED = 1 << 1
const MULTILINE = 1 << 12
const RADIO = 1 << 15
const PUSH_BUTTON = 1 << 16
const COMBO = 1 << 17
const MULTI_SELECT = 1 << 21
const COMB = 1 << 24
const HIDDEN = 1 << 1
const NO_VIEW = 1 << 5

/**
 * Read the fields of a fillable PDF.
 *
 * @param pdf The PDF's bytes.
 * @throws When the bytes are not a PDF; `WrongPasswordError` when the password does not open it.
 */
export function readPdfForm(pdf: Uint8Array, options: ReadPdfFormOptions = {}): PdfForm {
  if (!(pdf instanceof Uint8Array) || !startsWithPdfHeader(pdf)) throw new Error('Not a PDF file.')
  const file = PdfFile.parse(pdf, options.password ?? '')
  if (file.passwordRefused) throw new WrongPasswordError()
  if (file.encryptionUnsupported) throw new Error('This PDF is encrypted in a way that cannot be read.')

  const pages: PdfFormPage[] = []
  const fields: PdfFormField[] = []
  const { listed, order } = listedFields(file)
  const placed = new Map<PdfFormPlace, number>()
  file.pages().forEach((page, pageIndex) => {
    const shown = displayOf(page)
    pages.push({ width: shown.width, height: shown.height })
    const annotations = file.get(page.dict, 'Annots')
    if (!Array.isArray(annotations)) return
    let index = 0
    for (const entry of annotations) {
      const widget = file.resolve(entry)
      if (!(widget instanceof Map) || nameOf(file.get(widget, 'Subtype')) !== 'Widget') continue
      const listing = listingOf(file, widget)
      if (!listing) continue
      const { name, kind, readOnly, required } = listing
      const [x0, y0, x1, y1] = rectangle(file, widget)
      const place: PdfFormPlace = { page: pageIndex, rect: [Math.min(x0, x1), Math.min(y0, y1), Math.max(x0, x1), Math.max(y0, y1)] }
      placed.set(place, order.get(widget) ?? order.size)
      const known = listed.get(name)
      if (known) known.places.push(place)
      else listed.set(name, { ...listing, places: [place] })
      if (kind === 'button' || kind === 'signature') continue
      const flags = flagsOf(file, widget)
      place.id = `${pageIndex}:${index++}`
      const a = shown.place(x0, y0)
      const b = shown.place(x1, y1)
      const width = Math.abs(a.x - b.x)
      const height = Math.abs(a.y - b.y)
      const annotationFlags = numberOf(file.get(widget, 'F')) ?? 0
      const label = textOf(inherited(file, widget, 'TU'))
      fields.push({
        id: place.id,
        page: pageIndex,
        name,
        kind,
        x: Math.min(a.x, b.x),
        y: shown.height - Math.max(a.y, b.y),
        width,
        height,
        readOnly,
        required,
        hidden: (annotationFlags & (HIDDEN | NO_VIEW)) !== 0 || width === 0 || height === 0,
        ...(label ? { label } : {}),
        ...(kind === 'text' ? textParts(file, widget, flags) : {}),
        ...(kind === 'checkbox' || kind === 'radio' ? buttonParts(file, widget, entry, kind) : {}),
        ...(kind === 'dropdown' ? choiceParts(file, widget, flags) : {}),
      })
    }
  })
  // One the form does not list stays where its page put it, after those it does.
  const rank = (place: PdfFormPlace) => placed.get(place) ?? 0
  for (const { places } of listed.values()) places.sort((a, b) => rank(a) - rank(b))
  return { pages, fields, listed: [...listed.values()] }
}

/**
 * The form's own list (§12.7.2), by name, and the place of each control in it. A node with a named kid is a group of
 * fields; any other is a field, and its kids are its controls.
 */
function listedFields(file: PdfFile): { listed: Map<string, PdfFormListing>; order: Map<PdfDict, number> } {
  const listed = new Map<string, PdfFormListing>()
  const order = new Map<PdfDict, number>()
  const seen = new Set<PdfValue>()
  const visit = (entries: PdfValue): void => {
    for (const entry of Array.isArray(entries) ? entries : []) {
      const node = file.resolve(entry)
      // A broken file can list a group inside itself.
      if (!(node instanceof Map) || seen.has(node)) continue
      seen.add(node)
      const kids = file.get(node, 'Kids')
      const isGroup = Array.isArray(kids) && kids.some((kid) => isNamed(file, file.resolve(kid)))
      if (isGroup) {
        visit(kids)
        continue
      }
      for (const control of [node, ...(Array.isArray(kids) ? kids.map((kid) => file.resolve(kid)) : [])]) {
        if (control instanceof Map && !order.has(control)) order.set(control, order.size)
      }
      const listing = listingOf(file, node)
      if (listing && !listed.has(listing.name)) listed.set(listing.name, listing)
    }
  }
  const form = file.get(file.catalog, 'AcroForm')
  if (form instanceof Map) visit(file.get(form, 'Fields'))
  return { listed, order }
}

const isNamed = (file: PdfFile, node: PdfValue): boolean => node instanceof Map && textOf(file.get(node, 'T')) !== undefined

function listingOf(file: PdfFile, node: PdfDict): PdfFormListing | undefined {
  const flags = flagsOf(file, node)
  const kind = kindOf(nameOf(inherited(file, node, 'FT')), flags)
  if (!kind) return undefined
  return { name: fullName(file, node), kind, readOnly: (flags & READ_ONLY) !== 0, required: (flags & REQUIRED) !== 0, places: [] }
}

const flagsOf = (file: PdfFile, node: PdfDict): number => numberOf(inherited(file, node, 'Ff')) ?? 0

function kindOf(type: string | undefined, flags: number): PdfFormListing['kind'] | undefined {
  if (type === 'Tx') return 'text'
  if (type === 'Ch') return 'dropdown'
  if (type === 'Sig') return 'signature'
  if (type !== 'Btn') return undefined
  if (flags & PUSH_BUTTON) return 'button'
  return flags & RADIO ? 'radio' : 'checkbox'
}

function textParts(file: PdfFile, widget: PdfDict, flags: number): Partial<PdfFormField> {
  const maxLength = numberOf(inherited(file, widget, 'MaxLen'))
  const value = longText(file, inherited(file, widget, 'V'))
  return {
    align: alignOf(file, widget),
    ...(flags & MULTILINE ? { multiline: true } : {}),
    // §12.7.4.3 — a comb needs a length to divide its box by.
    ...(flags & COMB && maxLength ? { comb: true } : {}),
    ...(maxLength ? { maxLength } : {}),
    ...(value ? { value } : {}),
  }
}

function choiceParts(file: PdfFile, widget: PdfDict, flags: number): Partial<PdfFormField> {
  const listed = inherited(file, widget, 'Opt')
  const options: PdfFormOption[] = []
  for (const entry of Array.isArray(listed) ? listed : []) {
    const option = file.resolve(entry)
    const pair = Array.isArray(option)
    const value = textOf(pair ? file.resolve(option[0] ?? PDF_NULL) : option)
    if (value === undefined) continue
    options.push({ value, label: (pair ? textOf(file.resolve(option[1] ?? PDF_NULL)) : undefined) ?? value })
  }
  const chosen = inherited(file, widget, 'V')
  const made: PdfValue[] = Array.isArray(chosen) ? chosen : [chosen]
  const selected = made
    .map((value) => textOf(file.resolve(value)))
    .filter((v): v is string => v !== undefined && v !== '')
  return {
    align: alignOf(file, widget),
    options,
    ...(selected.length > 0 ? { selected } : {}),
    ...(flags & MULTI_SELECT && !(flags & COMBO) ? { multiple: true } : {}),
  }
}

/**
 * §12.7.4.2 — a button's own "on" state is the name in its normal appearance that is not `/Off`; `/Opt` can give the
 * states of a field better values, by each widget's place among the field's kids (or by the number a state is named).
 */
function buttonParts(file: PdfFile, widget: PdfDict, entry: PdfValue, kind: 'checkbox' | 'radio'): Partial<PdfFormField> {
  const set = nameOf(file.get(widget, 'AS')) ?? nameOf(inherited(file, widget, 'V'))
  // Of a radio group, the field says which of its buttons is on.
  const current = (kind === 'radio' ? nameOf(inherited(file, widget, 'V')) : undefined) ?? set
  const on = current !== undefined && current !== 'Off' ? current : undefined
  const states = onStates(file, widget)
  const state = on !== undefined && states.includes(on) ? on : (states[0] ?? (kind === 'checkbox' ? on : undefined))
  if (state === undefined) return { checked: false }
  return { onValue: optionValue(file, widget, entry, state) ?? state, checked: state === on }
}

function onStates(file: PdfFile, widget: PdfDict): string[] {
  const appearance = file.get(widget, 'AP')
  const normal = appearance instanceof Map ? file.get(appearance, 'N') : undefined
  return normal instanceof Map ? [...normal.keys()].filter((state) => state !== 'Off') : []
}

function optionValue(file: PdfFile, widget: PdfDict, entry: PdfValue, state: string): string | undefined {
  const listed = inherited(file, widget, 'Opt')
  if (!Array.isArray(listed)) return undefined
  const at = (index: number) => textOf(file.resolve(listed[index] ?? PDF_NULL))
  const parent = file.get(widget, 'Parent')
  const kids = parent instanceof Map ? file.get(parent, 'Kids') : undefined
  if (Array.isArray(kids)) {
    const place = kids.findIndex((kid) => (kid instanceof PdfRef && entry instanceof PdfRef ? kid.id === entry.id : file.resolve(kid) === widget))
    const value = place < 0 ? undefined : at(place)
    if (value !== undefined) return value
  } else if (listed.length === 1) {
    return at(0)
  }
  return /^\d+$/.test(state) ? at(Number(state)) : undefined
}

/** `dict[key]`, or the nearest parent's: a field's kids take what it says (§12.7.3.1). */
function inherited(file: PdfFile, widget: PdfDict, key: string): PdfValue {
  for (const node of lineage(file, widget)) {
    const value = file.get(node, key)
    if (value !== PDF_NULL) return value
  }
  return PDF_NULL
}

/** The widget's dictionary, then its field's, then each parent's. */
function* lineage(file: PdfFile, widget: PdfDict): Generator<PdfDict> {
  // A broken file can make a loop of its parents.
  const seen = new Set<PdfValue>()
  for (let node: PdfValue = widget; node instanceof Map && !seen.has(node); node = file.get(node, 'Parent')) {
    seen.add(node)
    yield node
  }
}

function fullName(file: PdfFile, widget: PdfDict): string {
  const parts: string[] = []
  for (const node of lineage(file, widget)) {
    const part = textOf(file.get(node, 'T'))
    if (part !== undefined) parts.unshift(part)
  }
  return parts.join('.')
}

function rectangle(file: PdfFile, widget: PdfDict): [number, number, number, number] {
  const rect = file.get(widget, 'Rect')
  const at = (i: number) => (Array.isArray(rect) ? (numberOf(file.resolve(rect[i] ?? PDF_NULL)) ?? 0) : 0)
  return [at(0), at(1), at(2), at(3)]
}

function alignOf(file: PdfFile, widget: PdfDict): 'left' | 'center' | 'right' {
  const own = numberOf(inherited(file, widget, 'Q'))
  const form = file.get(file.catalog, 'AcroForm')
  // §12.7.2 — the form's own `/Q` holds for a field that gives none.
  const q = own ?? (form instanceof Map ? numberOf(file.get(form, 'Q')) : undefined)
  return q === 1 ? 'center' : q === 2 ? 'right' : 'left'
}

/** A text field's value: a text string, or a stream of one (§12.7.4.3). */
function longText(file: PdfFile, value: PdfValue): string | undefined {
  if (!(value instanceof PdfStream)) return textOf(value)
  return textOf(Array.from(file.streamData(value), (byte) => String.fromCharCode(byte)).join(''))
}

const numberOf = (value: PdfValue): number | undefined => (typeof value === 'number' ? value : undefined)
const nameOf = (value: PdfValue): string | undefined => (value instanceof PdfName ? value.value : textOf(value))
