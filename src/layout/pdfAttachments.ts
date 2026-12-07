// Reading the files a PDF carries (ISO 32000-1 §7.11.4): the embedded file streams its file specifications hold,
// found through the catalog's `/Names` `/EmbeddedFiles` name tree and its `/AF` associated files (ISO 32000-2
// §14.13). The counterpart of `toPdf({ attachments })`, for an application that puts its own data in the PDF it
// writes and takes it out again when a person opens that PDF.
//
// It reads the file's objects through the engine's PDF reader (cross-reference tables and streams, object streams,
// a broken cross-reference recovered by scanning) and never interprets a page: no content stream is read, no font,
// no picture. A light entry of its own (`document-kit/pdf-attachments`), so reading an attachment does not load the
// layout engine.

import { Unzlib } from 'fflate';

import type { PdfDict, PdfValue } from '../ream/pdf/objects';
import { PDF_NULL, PdfHexString, PdfName, PdfStream } from '../ream/pdf/objects';
import { PdfFile } from '../ream/pdf-reader/document';
import { pdfTextString } from '../ream/pdf-reader/encodings';

/** One file a PDF carries, as {@link readPdfAttachments} reads it. */
export interface PdfAttachmentFile {
  /** Its name: the file specification's `/UF`, else `/F`, else its key in the name tree. */
  readonly name: string;
  /** The file, its filters undone. */
  readonly bytes: Uint8Array;
  /** Its media type (`/Subtype` of the embedded file stream), when the PDF states one. */
  readonly mimeType?: string;
  /** Its description (`/Desc`), when the PDF gives one. */
  readonly description?: string;
  /** How it relates to the document (`/AFRelationship`), when the PDF states it. */
  readonly relationship?: string;
}

/** Options for {@link readPdfAttachments}. */
export interface ReadPdfAttachmentsOptions {
  /** The password of an encrypted PDF (its user password); empty by default. */
  readonly password?: string;
  /**
   * The largest file to take out, bytes, after its filters are undone; 64 MiB by default. A larger one stops the
   * reading with an error naming it, before more than that is inflated: a small PDF can hold a stream that inflates
   * a thousandfold.
   */
  readonly maxBytes?: number;
  /** Read only the files with these names (as {@link PdfAttachmentFile.name} gives them). */
  readonly names?: ReadonlyArray<string>;
}

const DEFAULT_MAX_BYTES = 64 * 1024 * 1024;
const MAX_TREE_DEPTH = 32;
const MAX_FILES = 10_000;

/**
 * The files a PDF carries, in the order its name tree lists them, then any associated file (`/AF`) the tree does
 * not list. A file specification without an embedded file (a reference to a file elsewhere) is passed over.
 *
 * @param pdf     The PDF's bytes.
 * @param options Password, size limit, and which names to read.
 * @returns The files, empty when the PDF carries none.
 * @throws When the bytes are not a PDF, or a file is larger than `maxBytes`.
 */
export function readPdfAttachments(pdf: Uint8Array, options: ReadPdfAttachmentsOptions = {}): PdfAttachmentFile[] {
  if (!(pdf instanceof Uint8Array) || !startsWithPdfHeader(pdf)) throw new Error('Not a PDF file.');
  const file = PdfFile.parse(pdf, options.password ?? '');
  const maxBytes = options.maxBytes ?? DEFAULT_MAX_BYTES;
  const wanted = options.names ? new Set(options.names) : null;
  const catalog = file.catalog;
  const specs: Array<{ key: string | undefined; spec: PdfDict }> = [];
  const seen = new Set<PdfDict>();
  const take = (key: string | undefined, value: PdfValue): void => {
    const spec = file.resolve(value);
    if (!(spec instanceof Map) || seen.has(spec) || specs.length >= MAX_FILES) return;
    seen.add(spec);
    specs.push({ key, spec });
  };

  const names = file.resolve(catalog.get('Names') ?? false);
  const tree = names instanceof Map ? file.resolve(names.get('EmbeddedFiles') ?? false) : undefined;
  const visited = new Set<PdfDict>();
  const walk = (node: PdfValue, depth: number): void => {
    const resolved = file.resolve(node);
    if (!(resolved instanceof Map) || visited.has(resolved) || depth > MAX_TREE_DEPTH) return;
    visited.add(resolved);
    const pairs = file.resolve(resolved.get('Names') ?? false);
    if (Array.isArray(pairs)) {
      for (let i = 0; i + 1 < pairs.length; i += 2) take(textOf(file.resolve(pairs[i]!)), pairs[i + 1]!);
    }
    const kids = file.resolve(resolved.get('Kids') ?? false);
    if (Array.isArray(kids)) for (const kid of kids) walk(kid, depth + 1);
  };
  if (tree) walk(tree, 0);
  const associated = file.resolve(catalog.get('AF') ?? false);
  if (Array.isArray(associated)) for (const spec of associated) take(undefined, spec);

  const out: PdfAttachmentFile[] = [];
  for (const { key, spec } of specs) {
    const embedded = file.resolve(spec.get('EF') ?? false);
    if (!(embedded instanceof Map)) continue;
    const stream = file.resolve(embedded.get('UF') ?? embedded.get('F') ?? false);
    if (!(stream instanceof PdfStream)) continue;
    const name = textOf(file.resolve(spec.get('UF') ?? false)) ?? textOf(file.resolve(spec.get('F') ?? false)) ?? key;
    if (name === undefined || (wanted && !wanted.has(name))) continue;
    const subtype = file.resolve(stream.dict.get('Subtype') ?? false);
    const description = textOf(file.resolve(spec.get('Desc') ?? false));
    const relationship = file.resolve(spec.get('AFRelationship') ?? false);
    out.push({
      name,
      bytes: streamBytes(file, stream, name, maxBytes),
      ...(subtype instanceof PdfName ? { mimeType: subtype.value } : {}),
      ...(description !== undefined ? { description } : {}),
      ...(relationship instanceof PdfName ? { relationship: relationship.value } : {}),
    });
  }
  return out;
}

function startsWithPdfHeader(bytes: Uint8Array): boolean {
  // §7.5.2 — the header is in the first line; readers accept it within the first kilobyte.
  const head = new TextDecoder('latin1').decode(bytes.subarray(0, 1024));
  return head.includes('%PDF-');
}

/** A PDF text string (§7.9.2.2) as text, or undefined for anything else. */
function textOf(value: PdfValue): string | undefined {
  if (value instanceof PdfHexString) return pdfTextString(value.bytes);
  if (typeof value === 'string') return pdfTextString(Uint8Array.from(value, (c) => c.charCodeAt(0) & 0xff));
  return undefined;
}

/**
 * The stream's bytes with its filters undone, no more than `maxBytes` of them. A stream that is stored as it is, or
 * deflated with no predictor (what writers almost always do with an attachment), is read here, the inflating
 * stopped as soon as it passes the limit; any other filter chain goes through the reader's own decoding and is
 * measured after.
 */
function streamBytes(file: PdfFile, stream: PdfStream, name: string, maxBytes: number): Uint8Array {
  const tooLarge = () => new Error(`The attachment "${name}" is larger than ${maxBytes} bytes.`);
  const filter = file.resolve(stream.dict.get('Filter') ?? false);
  const listed: PdfValue[] = Array.isArray(filter) ? filter : filter === false || filter === PDF_NULL ? [] : [filter];
  const filters = listed.map((f) => file.resolve(f));
  const params = file.resolve(stream.dict.get('DecodeParms') ?? false);
  if (filters.length === 0) {
    if (stream.data.byteLength > maxBytes) throw tooLarge();
    return stream.data.slice();
  }
  const flate = filters.length === 1 && filters[0] instanceof PdfName && (filters[0].value === 'FlateDecode' || filters[0].value === 'Fl');
  if (flate && !(params instanceof Map) && !(Array.isArray(params) && params.some((p) => file.resolve(p) instanceof Map))) {
    return boundedInflate(stream.data, maxBytes, tooLarge);
  }
  const bytes = file.streamData(stream);
  if (bytes.byteLength > maxBytes) throw tooLarge();
  return bytes;
}

function boundedInflate(data: Uint8Array, maxBytes: number, tooLarge: () => Error): Uint8Array {
  const parts: Uint8Array[] = [];
  let total = 0;
  let over = false;
  const inflater = new Unzlib((chunk) => {
    total += chunk.byteLength;
    if (total > maxBytes) {
      over = true;
      throw tooLarge();
    }
    parts.push(chunk);
  });
  // A kilobyte in at a time: the most one push can inflate to is about a megabyte.
  const step = 1024;
  try {
    for (let at = 0; at < data.byteLength; at += step) {
      inflater.push(data.subarray(at, Math.min(at + step, data.byteLength)), at + step >= data.byteLength);
    }
  } catch {
    throw over ? tooLarge() : new Error('An attachment in this PDF is damaged and could not be inflated.');
  }
  const out = new Uint8Array(total);
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.byteLength;
  }
  return out;
}
