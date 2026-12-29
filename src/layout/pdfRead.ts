// What the light entries that read a PDF's own objects share (`document-kit/pdf-attachments`,
// `document-kit/pdf-form`): the check that the bytes are a PDF at all, and a PDF text string as text.

import type { PdfValue } from '../ream/pdf/objects';
import { PdfHexString } from '../ream/pdf/objects';
import { pdfTextString } from '../ream/pdf-reader/encodings';

/** Whether the bytes begin as a PDF does. */
export function startsWithPdfHeader(bytes: Uint8Array): boolean {
  // §7.5.2 — the header is in the first line; readers accept it within the first kilobyte.
  const head = new TextDecoder('latin1').decode(bytes.subarray(0, 1024));
  return head.includes('%PDF-');
}

/** A PDF text string (§7.9.2.2) as text, or undefined for anything else. */
export function textOf(value: PdfValue): string | undefined {
  if (value instanceof PdfHexString) return pdfTextString(value.bytes);
  if (typeof value === 'string') return pdfTextString(Uint8Array.from(value, (c) => c.charCodeAt(0) & 0xff));
  return undefined;
}
