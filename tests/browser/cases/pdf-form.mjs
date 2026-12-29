// A fillable PDF read in the browser, its Word overlay written and laid out: the built `document-kit/pdf-form`.

import { writeDocx } from 'document-kit/docx';
import { createFontProvider, docxToPdf } from 'document-kit/layout';
import { pdfFormDocument, readPdfForm } from 'document-kit/pdf-form';

function check(condition, message) {
  if (!condition) throw new Error(message);
}

/** A made-up form of one text field and one check box. */
function form() {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R 5 0 R] >> >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Annots [4 0 R 5 0 R] >>',
    '<< /Subtype /Widget /FT /Tx /T (sample) /Rect [72 700 172 716] >>',
    '<< /Subtype /Widget /FT /Btn /T (agree) /Rect [72 660 84 672] /AP << /N << /Yes null /Off null >> >> >>',
  ];
  let pdf = '%PDF-1.7\n';
  const offsets = objects.map((body, i) => {
    const at = pdf.length;
    pdf += `${i + 1} 0 obj\n${body}\nendobj\n`;
    return at;
  });
  const start = pdf.length;
  pdf += `xref\n0 6\n0000000000 65535 f \n${offsets.map((at) => `${String(at).padStart(10, '0')} 00000 n \n`).join('')}`;
  return new TextEncoder().encode(`${pdf}trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${start}\n%%EOF\n`);
}

async function pagePicture() {
  const canvas = new OffscreenCanvas(612, 792);
  const context = canvas.getContext('2d');
  context.fillStyle = '#f4f4f4';
  context.fillRect(0, 0, 612, 792);
  return { bytes: new Uint8Array(await (await canvas.convertToBlob({ type: 'image/png' })).arrayBuffer()) };
}

export default async function run(ctx) {
  const read = readPdfForm(form());
  check(read.fields.map((f) => f.name).join() === 'sample,agree', 'the fields were not read');
  check(read.fields[1].onValue === 'Yes', 'the check box has no value');
  const { document, issues } = pdfFormDocument(read, [await pagePicture()], { '0:0': 'A made-up answer longer than its box', '0:1': true });
  check(issues.length === 1 && issues[0].kind === 'overflow', 'the long answer was not named');
  const docx = await writeDocx(document);
  const pdf = await docxToPdf(docx, { fonts: createFontProvider(({ file }) => ctx.loadFont(file)) });
  check(pdf.pageCount === 1, `expected one page, got ${pdf.pageCount}`);
  return { fields: read.fields.length, docxBytes: docx.length, pdfBytes: pdf.bytes.length };
}
