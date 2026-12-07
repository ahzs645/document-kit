// Files carried inside the PDF (toPdf/docxToPdf `attachments`) and read back
// (readPdfAttachments, `document-kit/pdf-attachments`); docs/layout.md.

import { zlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { createFontProvider, docxToPdf, layoutDocx, readPdfAttachments } from '../../src/layout';
import { readPdfAttachments as lightReader } from '../../src/layout/pdfAttachmentsEntry';
import { diskLoader, sampleDocx } from './sample';

const fonts = createFontProvider(diskLoader);
const encoder = new TextEncoder();
const data = encoder.encode(JSON.stringify({ kind: 'made-up', values: [1, 2, 3], note: 'Ünïcode ✓' }));
const csv = encoder.encode('a,b\n1,2\n');

describe('attachments written with the PDF', () => {
  it('reads back byte for byte, with name, media type, description and relationship', async () => {
    const laid = await layoutDocx(await sampleDocx({ rows: 3 }), { fonts });
    const pdf = laid.toPdf({
      attachments: [
        { name: 'source.json', bytes: data, mimeType: 'application/json', description: 'The data, made up', relationship: 'Source' },
        { name: 'table.csv', bytes: csv, mimeType: 'text/csv' },
      ],
    });
    const files = readPdfAttachments(pdf.bytes);
    expect(files.map((f) => f.name)).toEqual(['source.json', 'table.csv']);
    expect(files[0]).toEqual({
      name: 'source.json',
      bytes: data,
      mimeType: 'application/json',
      description: 'The data, made up',
      relationship: 'Source',
    });
    expect(files[1]!.bytes).toEqual(csv);
    expect(files[1]!.mimeType).toBe('text/csv');
    expect(files[1]!.relationship).toBe('Unspecified');
    expect(lightReader(pdf.bytes, { names: ['table.csv'] }).map((f) => f.name)).toEqual(['table.csv']);
    // The pages are the same with or without them.
    expect(pdf.pageCount).toBe(laid.toPdf().pageCount);
    expect(readPdfAttachments(laid.toPdf().bytes)).toEqual([]);
  });

  it('goes through docxToPdf too', async () => {
    const pdf = await docxToPdf(await sampleDocx({ rows: 3 }), {
      fonts,
      attachments: [{ name: 'x.json', bytes: data, mimeType: 'application/json' }],
    });
    expect(readPdfAttachments(pdf.bytes)[0]!.bytes).toEqual(data);
  });

  it('is left out, each with a loss, where the PDF/A level forbids embedded files', async () => {
    const laid = await layoutDocx(await sampleDocx({ rows: 3 }), { fonts, pdfA: 'PDF/A-2b' });
    const pdf = laid.toPdf({ attachments: [{ name: 'x.json', bytes: data, mimeType: 'application/json' }] });
    expect(readPdfAttachments(pdf.bytes)).toEqual([]);
    expect(pdf.losses).toContainEqual(expect.objectContaining({ severity: 'dropped', feature: 'attachments' }));
    const three = await layoutDocx(await sampleDocx({ rows: 3 }), { fonts, pdfA: 'PDF/A-3b' });
    const kept = three.toPdf({ attachments: [{ name: 'x.json', bytes: data, mimeType: 'application/json' }] });
    expect(readPdfAttachments(kept.bytes).map((f) => f.name)).toEqual(['x.json']);
  });

  it('refuses a malformed attachment, naming it', async () => {
    const laid = await layoutDocx(await sampleDocx({ rows: 1 }), { fonts });
    const file = { name: 'x.json', bytes: data, mimeType: 'application/json' };
    expect(() => laid.toPdf({ attachments: [file, file] })).toThrow(/Two PDF attachments are named "x.json"/);
    expect(() => laid.toPdf({ attachments: [{ ...file, name: ' ' }] })).toThrow(/needs a name/);
    expect(() => laid.toPdf({ attachments: [{ ...file, mimeType: 'json' }] })).toThrow(/"x.json" needs a media type/);
    const notBytes = { ...file, bytes: [1, 2] as unknown as Uint8Array };
    expect(() => laid.toPdf({ attachments: [notBytes] })).toThrow(/"x.json" has no bytes/);
  });
});

/** A small PDF written by hand: one empty page and the given objects after the page tree, classic xref. */
function handMadePdf(catalogExtra: string, objects: Array<string | Uint8Array>): Uint8Array {
  const parts: Uint8Array[] = [];
  const offsets: number[] = [];
  let length = 0;
  const put = (chunk: string | Uint8Array) => {
    const bytes = typeof chunk === 'string' ? encoder.encode(chunk) : chunk;
    parts.push(bytes);
    length += bytes.length;
  };
  put('%PDF-1.7\n');
  const all = [
    `<< /Type /Catalog /Pages 2 0 R ${catalogExtra} >>`,
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>',
    ...objects,
  ];
  all.forEach((object, index) => {
    offsets.push(length);
    put(`${index + 1} 0 obj\n`);
    put(object);
    put('\nendobj\n');
  });
  const xref = length;
  put(`xref\n0 ${all.length + 1}\n0000000000 65535 f \n`);
  for (const offset of offsets) put(`${String(offset).padStart(10, '0')} 00000 n \n`);
  put(`trailer\n<< /Size ${all.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  const out = new Uint8Array(length);
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

function streamObject(dict: string, bytes: Uint8Array): Uint8Array {
  const head = encoder.encode(`<< ${dict} /Length ${bytes.length} >>\nstream\n`);
  const tail = encoder.encode('\nendstream');
  const out = new Uint8Array(head.length + bytes.length + tail.length);
  out.set(head);
  out.set(bytes, head.length);
  out.set(tail, head.length + bytes.length);
  return out;
}

describe('readPdfAttachments on a PDF from elsewhere', () => {
  it('follows a name tree with kids, inflates a deflated file and reads a UTF-16 name', async () => {
    const deflated = zlibSync(data);
    const pdf = handMadePdf('/Names << /EmbeddedFiles 4 0 R >>', [
      '<< /Kids [5 0 R] >>',
      '<< /Limits [(a) (z)] /Names [(ignored-key) 6 0 R (plain.txt) 8 0 R] >>',
      // "données.json" as a UTF-16BE text string.
      '<< /Type /Filespec /F (donnees.json) /UF <FEFF0064006F006E006E00E900650073002E006A0073006F006E> /EF << /F 7 0 R >> >>',
      streamObject('/Type /EmbeddedFile /Subtype /application#2Fjson /Filter /FlateDecode', deflated),
      '<< /Type /Filespec /F (plain.txt) /EF << /F 9 0 R >> /Desc (Plain) >>',
      streamObject('/Type /EmbeddedFile', csv),
    ]);
    const files = readPdfAttachments(pdf);
    expect(files.map((f) => f.name)).toEqual(['données.json', 'plain.txt']);
    expect(files[0]!.bytes).toEqual(data);
    expect(files[0]!.mimeType).toBe('application/json');
    expect(files[1]).toEqual({ name: 'plain.txt', bytes: csv, description: 'Plain' });
  });

  it('stops inflating a file past maxBytes', () => {
    const big = zlibSync(new Uint8Array(4 * 1024 * 1024));
    const pdf = handMadePdf('/Names << /EmbeddedFiles << /Names [(zeros.bin) 4 0 R] >> >>', [
      '<< /Type /Filespec /F (zeros.bin) /EF << /F 5 0 R >> >>',
      streamObject('/Type /EmbeddedFile /Filter /FlateDecode', big),
    ]);
    expect(() => readPdfAttachments(pdf, { maxBytes: 64 * 1024 })).toThrow(/"zeros.bin" is larger than 65536 bytes/);
    expect(readPdfAttachments(pdf)[0]!.bytes.length).toBe(4 * 1024 * 1024);
  });

  it('passes over a file specification with nothing embedded, and refuses what is not a PDF', () => {
    const pdf = handMadePdf('/Names << /EmbeddedFiles << /Names [(far.txt) 4 0 R] >> >>', [
      '<< /Type /Filespec /F (far.txt) >>',
    ]);
    expect(readPdfAttachments(pdf)).toEqual([]);
    expect(() => readPdfAttachments(encoder.encode('{"not":"a pdf"}'))).toThrow(/Not a PDF/);
  });
});
