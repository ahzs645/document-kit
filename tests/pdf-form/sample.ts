// A made-up fillable PDF, written object by object so that a test can say exactly what the file holds.

const encoder = new TextEncoder()

/** The objects `1 0 obj`, `2 0 obj` … as a PDF whose catalog is object 1. */
export function pdfOf(objects: readonly string[]): Uint8Array {
  let out = '%PDF-1.7\n'
  const offsets = objects.map((body, i) => {
    const at = out.length
    out += `${i + 1} 0 obj\n${body}\nendobj\n`
    return at
  })
  const start = out.length
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.map((at) => `${String(at).padStart(10, '0')} 00000 n \n`).join('')}`
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${start}\n%%EOF\n`
  return encoder.encode(out)
}

export interface SamplePage {
  /** Each a widget's dictionary entries, without `/Type` and `/Subtype`. */
  widgets: readonly string[]
  /** The page's own entries; a letter page by default. */
  page?: string
}

/** A form with these pages. `extra` objects are numbered after the pages' own and named by `ref(i)`. */
export function formPdf(pages: readonly SamplePage[], extra: readonly string[] = [], acroForm = ''): Uint8Array {
  const kids = pages.map((_, i) => `${3 + i} 0 R`).join(' ')
  return pdfOf([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << ${acroForm.includes('/Fields') ? '' : '/Fields [] '}${acroForm} >> >>`,
    `<< /Type /Pages /Count ${pages.length} /Kids [${kids}] >>`,
    ...pages.map(
      ({ widgets, page = '/MediaBox [0 0 612 792]' }) =>
        `<< /Type /Page /Parent 2 0 R ${page} /Annots [${widgets.map((w) => (/^\d+ 0 R$/.test(w) ? w : `<< /Type /Annot /Subtype /Widget ${w} >>`)).join(' ')}] >>`,
    ),
    ...extra,
  ])
}

/** The reference to `extra[i]` of a form with this many pages. */
export const ref = (pageCount: number, i: number): string => `${3 + pageCount + i} 0 R`
/** The appearance of a button with this "on" state. */
export const states = (on: string): string => `/AP << /N << /${on} null /Off null >> >>`
