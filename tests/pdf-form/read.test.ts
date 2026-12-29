// The fields of a fillable PDF (`document-kit/pdf-form`). Made-up forms throughout.
import { describe, expect, it } from 'vitest'

import { readPdfForm, WrongPasswordError } from '../../src/pdf-form'
import { Ream } from '../../src/ream/core/converter/ream'
import { fontFile, sampleDocx } from '../layout/sample'
import { formPdf, pdfOf, ref, states } from './sample'

const only = (widget: string, page?: string) => readPdfForm(formPdf([{ widgets: [widget], ...(page ? { page } : {}) }])).fields[0]!

describe('text fields', () => {
  it('gives name, box from the top left, and what the field takes', () => {
    const form = readPdfForm(
      formPdf([{ widgets: ['/FT /Tx /T (sample_id) /TU (Sample number) /Rect [72 700 272 720] /MaxLen 9 /Ff 16777218 /Q 2 /V (AB-12)'] }]),
    )
    expect(form.pages).toEqual([{ width: 612, height: 792 }])
    expect(form.fields).toEqual([
      {
        id: '0:0', page: 0, name: 'sample_id', kind: 'text', x: 72, y: 72, width: 200, height: 20, readOnly: false, required: true,
        hidden: false, label: 'Sample number', align: 'right', comb: true, maxLength: 9, value: 'AB-12',
      },
    ])
  })

  it('reads a value in UTF-16, and one kept as a stream', () => {
    expect(only('/FT /Tx /T (a) /Rect [0 0 9 9] /V <FEFF00E92713>').value).toBe('é✓')
    const stream = readPdfForm(formPdf([{ widgets: [`/FT /Tx /T (a) /Rect [0 0 9 9] /Ff 4096 /V ${ref(1, 0)}`] }], ['<< /Length 8 >>\nstream\nLong one\nendstream'])).fields[0]!
    expect(stream).toMatchObject({ value: 'Long one', multiline: true })
  })

  it('takes a parent\'s type, flags and length, and joins the names', () => {
    const { fields } = readPdfForm(formPdf([{ widgets: [`/T (city) /Parent ${ref(1, 0)} /Rect [0 0 9 9]`] }], ['<< /T (address) /FT /Tx /Ff 1 /MaxLen 30 >>']))
    expect(fields[0]).toMatchObject({ name: 'address.city', readOnly: true, maxLength: 30 })
  })

  it('takes the form\'s own alignment where the field gives none', () => {
    const form = readPdfForm(formPdf([{ widgets: ['/FT /Tx /T (a) /Rect [0 0 9 9]', '/FT /Tx /T (b) /Q 0 /Rect [0 0 9 9]'] }], [], '/Q 1'))
    expect(form.fields.map((f) => f.align)).toEqual(['center', 'left'])
  })
})

describe('the page as it is shown', () => {
  it('turns and crops a field\'s box with its page', () => {
    const widget = '/FT /Tx /T (a) /Rect [100 200 150 220]'
    expect(only(widget, '/MediaBox [0 0 612 792] /Rotate 90')).toMatchObject({ x: 200, y: 100, width: 20, height: 50 })
    expect(only(widget, '/MediaBox [0 0 612 792] /Rotate 180')).toMatchObject({ x: 462, y: 200, width: 50, height: 20 })
    expect(only(widget, '/MediaBox [0 0 612 792] /Rotate 270')).toMatchObject({ x: 572, y: 462, width: 20, height: 50 })
    expect(only(widget, '/MediaBox [0 0 612 792] /CropBox [50 100 562 692]')).toMatchObject({ x: 50, y: 472, width: 50, height: 20 })
    expect(readPdfForm(formPdf([{ widgets: [], page: '/MediaBox [0 0 612 792] /Rotate 90' }])).pages).toEqual([{ width: 792, height: 612 }])
  })

  it('says which fields the PDF does not show', () => {
    const form = readPdfForm(formPdf([{ widgets: ['/F 4', '/F 6', '/F 32'].map((f, i) => `/FT /Tx /T (f${i}) ${f} /Rect [0 0 9 9]`).concat('/FT /Tx /T (none) /Rect [0 0 0 0]') }]))
    expect(form.fields.map((f) => f.hidden)).toEqual([false, true, true, true])
  })

  it('numbers fields page by page and leaves out buttons to press and signatures', () => {
    const form = readPdfForm(
      formPdf([
        { widgets: ['/FT /Btn /Ff 65536 /T (print) /Rect [0 0 9 9]', '/FT /Tx /T (a) /Rect [0 0 9 9]', '/FT /Sig /T (s) /Rect [0 0 9 9]', '/FT /Tx /T (b) /Rect [0 0 9 9]'] },
        { widgets: ['/FT /Tx /T (a) /Rect [0 0 9 9]'] },
      ]),
    )
    expect(form.fields.map((f) => [f.id, f.name])).toEqual([['0:0', 'a'], ['0:1', 'b'], ['1:0', 'a']])
  })
})

describe('buttons', () => {
  it('gives a check box\'s own value and whether it is on', () => {
    expect(only(`/FT /Btn /T (a) /Rect [0 0 9 9] /AS /Agree ${states('Agree')}`)).toMatchObject({ kind: 'checkbox', onValue: 'Agree', checked: true })
    expect(only(`/FT /Btn /T (a) /Rect [0 0 9 9] /AS /Off ${states('Agree')}`)).toMatchObject({ onValue: 'Agree', checked: false })
    expect(only('/FT /Btn /T (a) /Rect [0 0 9 9]')).not.toHaveProperty('onValue')
  })

  const group = (parent: string, on: readonly string[]) =>
    readPdfForm(
      formPdf(
        [{ widgets: on.map((_, i) => ref(1, 1 + i)) }],
        [`<< /FT /Btn /Ff 32768 /T (size) ${parent} /Kids [${on.map((_, i) => ref(1, 1 + i)).join(' ')}] >>`, ...on.map((s) => `<< /Subtype /Widget /Parent ${ref(1, 0)} /Rect [0 0 9 9] ${states(s)} >>`)],
      ),
    ).fields.map((f) => [f.name, f.kind, f.onValue, f.checked])

  it('gives each radio button of a group its own value, and the one the field says is on', () => {
    expect(group('/V /Large', ['Small', 'Large'])).toEqual([['size', 'radio', 'Small', false], ['size', 'radio', 'Large', true]])
  })

  it('takes better values from the field\'s /Opt, in the order of its buttons', () => {
    expect(group('/V /1 /Opt [(Under 5 kg) (5 kg or more)]', ['0', '1'])).toEqual([['size', 'radio', 'Under 5 kg', false], ['size', 'radio', '5 kg or more', true]])
  })
})

describe('dropdowns', () => {
  it('gives choices with what is stored and what is shown, and the ones made', () => {
    expect(only('/FT /Ch /T (a) /Rect [0 0 9 9] /Opt [[(n) (North)] (South)] /V (n)')).toMatchObject({
      kind: 'dropdown', options: [{ value: 'n', label: 'North' }, { value: 'South', label: 'South' }], selected: ['n'],
    })
    expect(only('/FT /Ch /T (a) /Rect [0 0 9 9] /Opt [(x) (y) (z)] /V [(x) (z)]').selected).toEqual(['x', 'z'])
  })
})

describe('files that are not forms, or are broken', () => {
  it('gives no fields for a PDF without any, and stops at what is no PDF', () => {
    expect(readPdfForm(formPdf([{ widgets: [] }])).fields).toEqual([])
    expect(() => readPdfForm(new TextEncoder().encode('PK not a pdf'))).toThrow('Not a PDF file.')
  })

  it('opens an encrypted PDF with its password only', async () => {
    const pdf = await Ream.parse(await sampleDocx({ rows: 1 })).convert('pdf', {
      fonts: { regular: fontFile('Arimo-Regular.ttf'), bold: fontFile('Arimo-Bold.ttf') },
      encrypt: { userPassword: 'made-up', ownerPassword: 'made-up-owner' },
    })
    expect(readPdfForm(pdf, { password: 'made-up' }).pages).toHaveLength(1)
    expect(() => readPdfForm(pdf)).toThrow(WrongPasswordError)
  })

  it('does not hang on a field that is its own parent', () => {
    const { fields } = readPdfForm(formPdf([{ widgets: [ref(1, 0)] }], [`<< /Subtype /Widget /FT /Tx /T (a) /Rect [0 0 9 9] /Parent ${ref(1, 0)} >>`]))
    expect(fields.map((f) => f.name)).toEqual(['a'])
  })

  it('reads a file whose cross-reference table is wrong', () => {
    const good = new TextDecoder().decode(formPdf([{ widgets: ['/FT /Tx /T (a) /Rect [0 0 9 9]'] }]))
    expect(readPdfForm(new TextEncoder().encode(good.replace(/startxref\n\d+/, 'startxref\n7'))).fields).toHaveLength(1)
  })

  it('finds every field of such a file behind data that looks like the start of a text', () => {
    const data = '(((( << <a ( [ 9 0 obj (('
    const picture = (length: number) => `<< /Length ${length} >>\nstream\n${data}\nendstream`
    const pdf = pdfOf([
      '<< /Type /Catalog /Pages 3 0 R >>',
      picture(data.length),
      '<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
      picture(data.length),
      '<< /Type /Page /Parent 3 0 R /MediaBox [0 0 200 100] /Annots [6 0 R 8 0 R] >>',
      '<< /Subtype /Widget /FT /Tx /T (first) /Rect [0 0 9 9] >>',
      picture(5), // a length that stops short of the data's end
      '<< /Subtype /Widget /FT /Tx /T (second) /Rect [0 0 9 9] >>',
    ])
    const lost = new TextEncoder().encode(new TextDecoder().decode(pdf).replace(/startxref\n\d+/, 'startxref\n99999999'))
    const form = readPdfForm(lost)
    expect(form.pages).toEqual([{ width: 200, height: 100 }])
    expect(form.fields.map((f) => f.name)).toEqual(['first', 'second'])
  })

  it('reads a file whose table points a few bytes wide of its objects', () => {
    const good = new TextDecoder().decode(formPdf([{ widgets: ['/FT /Tx /T (a) /Rect [0 0 9 9]', ref(1, 0)] }], ['<< /Subtype /Widget /FT /Tx /T (b) /Rect [0 0 9 9] >>']))
    const wide = good.replace('%PDF-1.7\n', '%PDF-1.7\n%made up\n').replace(/startxref\n(\d+)/, (_, at) => `startxref\n${Number(at) + 9}`)
    expect(readPdfForm(new TextEncoder().encode(wide)).fields.map((f) => f.name)).toEqual(['a', 'b'])
  })

  it('asks for the password of an encrypted file whose table is lost', async () => {
    const pdf = await Ream.parse(await sampleDocx({ rows: 1 })).convert('pdf', {
      fonts: { regular: fontFile('Arimo-Regular.ttf'), bold: fontFile('Arimo-Bold.ttf') },
      encrypt: { userPassword: 'made-up', ownerPassword: 'made-up-owner' },
    })
    const lost = Uint8Array.from(Buffer.from(Buffer.from(pdf).toString('latin1').replace(/startxref\s+\d+/, 'startxref\n99999999'), 'latin1'))
    expect(() => readPdfForm(lost)).toThrow(WrongPasswordError)
    expect(readPdfForm(lost, { password: 'made-up' }).pages).toHaveLength(1)
  })
})

describe('the form\'s own list of fields', () => {
  const [first, second, third] = [ref(1, 0), ref(1, 1), ref(1, 2)]

  it('keeps the form\'s order, and lists buttons to press, signatures and fields on no page', () => {
    const form = readPdfForm(
      formPdf(
        [{ widgets: ['/FT /Tx /T (loose) /Rect [0 0 9 9]', third, second, first] }],
        [
          '<< /Subtype /Widget /FT /Sig /T (signed) /Rect [30 40 10 20] >>',
          '<< /Subtype /Widget /FT /Btn /Ff 65536 /T (print) /Rect [0 0 9 9] >>',
          '<< /Subtype /Widget /FT /Tx /Ff 2 /T (name) /Rect [1 2 3 4] >>',
          '<< /FT /Tx /Ff 1 /T (total) >>',
        ],
        `/Fields [${first} ${second} ${third} ${ref(1, 3)}]`,
      ),
    )
    expect(form.fields.map((f) => [f.id, f.name])).toEqual([['0:0', 'loose'], ['0:1', 'name']])
    expect(form.listed).toEqual([
      { name: 'signed', kind: 'signature', readOnly: false, required: false, places: [{ page: 0, rect: [10, 20, 30, 40] }] },
      { name: 'print', kind: 'button', readOnly: false, required: false, places: [{ page: 0, rect: [0, 0, 9, 9] }] },
      { name: 'name', kind: 'text', readOnly: false, required: true, places: [{ page: 0, rect: [1, 2, 3, 4], id: '0:1' }] },
      { name: 'total', kind: 'text', readOnly: true, required: false, places: [] },
      { name: 'loose', kind: 'text', readOnly: false, required: false, places: [{ page: 0, rect: [0, 0, 9, 9], id: '0:0' }] },
    ])
  })

  it('lists a group\'s fields by full name, one name once, and stops at a group inside itself', () => {
    const form = readPdfForm(
      formPdf(
        [{ widgets: [second, third] }],
        [
          `<< /T (address) /FT /Tx /Kids [${second} ${third} ${first}] >>`,
          `<< /Subtype /Widget /T (city) /Parent ${first} /Rect [0 0 9 9] >>`,
          `<< /Subtype /Widget /T (city) /Parent ${first} /Rect [0 0 9 9] >>`,
        ],
        `/Fields [${first}]`,
      ),
    )
    expect(form.listed.map((f) => [f.name, f.places.map((p) => p.id)])).toEqual([['address.city', ['0:0', '0:1']]])
  })

  it('gives a field\'s controls in the field\'s order, not the page\'s', () => {
    const button = (on: string) => `<< /Subtype /Widget /Parent ${first} /Rect [0 0 9 9] ${states(on)} >>`
    const form = readPdfForm(
      formPdf([{ widgets: [third, second] }], [`<< /FT /Btn /Ff 32768 /T (size) /Kids [${second} ${third}] >>`, button('Small'), button('Large')], `/Fields [${first}]`),
    )
    expect(form.fields.map((f) => f.onValue)).toEqual(['Large', 'Small'])
    expect(form.listed[0]!.places.map((p) => p.id)).toEqual(['0:1', '0:0'])
  })

  it('gives a box before the page\'s turn and crop', () => {
    const page = '/MediaBox [0 0 612 792] /CropBox [50 100 562 692] /Rotate 90'
    expect(readPdfForm(formPdf([{ widgets: ['/FT /Tx /T (a) /Rect [100 200 150 220]'], page }])).listed[0]!.places[0]!.rect).toEqual([100, 200, 150, 220])
  })

  it('tells a list box that takes several choices', () => {
    const multiple = (flags: number) => only(`/FT /Ch /Ff ${flags} /T (a) /Rect [0 0 9 9] /Opt [(x)]`).multiple
    expect([0, 1 << 21, (1 << 21) | (1 << 17)].map(multiple)).toEqual([undefined, true, undefined])
  })
})
