// Shared by the layout engine and the caller's lightweight coverage checks.
import { BigEndianReader } from './binary-reader';

export function buildCmap(raw: Uint8Array): (cp: number) => number {
  const r = new BigEndianReader(raw);
  r.u16();
  const numTables = r.u16();

  if (4 + numTables * 8 > raw.length) throw new Error('Truncated cmap directory');

  interface SubtableRecord {
    readonly platform: number;
    readonly encoding: number;
    readonly absoluteOffset: number;
    readonly format: number;
  }
  const subtables: Array<SubtableRecord> = [];
  for (let i = 0; i < numTables; i++) {
    const platform = r.u16();
    const encoding = r.u16();
    const relOffset = r.u32();
    const absoluteOffset = relOffset;
    if (absoluteOffset + 2 > raw.length) continue;
    const peek = new BigEndianReader(raw, absoluteOffset);
    const format = peek.u16();
    subtables.push({ platform, encoding, absoluteOffset, format });
  }

  const priorities: ReadonlyArray<{ readonly platform: number; readonly encoding: number }> = [
    { platform: 3, encoding: 10 },
    { platform: 0, encoding: 4 },
    { platform: 0, encoding: 6 },
    { platform: 3, encoding: 1 },
    { platform: 0, encoding: 3 },
    { platform: 0, encoding: 1 },
    { platform: 0, encoding: 0 },
  ];

  let chosen: SubtableRecord | undefined;
  for (const want of priorities) {
    chosen = subtables.find((s) => s.platform === want.platform && s.encoding === want.encoding);
    if (chosen) break;
  }
  if (!chosen) chosen = subtables[0];
  if (!chosen) return () => 0;

  if (chosen.format === 4) return buildCmapFormat4(raw, chosen.absoluteOffset);
  if (chosen.format === 12) return buildCmapFormat12(raw, chosen.absoluteOffset);
  throw new Error(`Unsupported cmap subtable format: ${chosen.format}`);
}

function buildCmapFormat4(raw: Uint8Array, offset: number): (cp: number) => number {
  const r = new BigEndianReader(raw, offset);
  r.u16();
  r.u16();
  r.u16();
  const segCountX2 = r.u16();
  const segCount = segCountX2 >> 1;
  r.skip(6);

  if (offset + 16 + segCount * 8 > raw.length) throw new Error('Truncated cmap segments');
  const endCode = new Uint16Array(segCount);
  for (let i = 0; i < segCount; i++) endCode[i] = r.u16();
  r.u16();
  const startCode = new Uint16Array(segCount);
  for (let i = 0; i < segCount; i++) startCode[i] = r.u16();
  const idDelta = new Int16Array(segCount);
  for (let i = 0; i < segCount; i++) idDelta[i] = r.i16();

  const idRangeOffsetPos = r.offset;
  const idRangeOffset = new Uint16Array(segCount);
  for (let i = 0; i < segCount; i++) idRangeOffset[i] = r.u16();

  return (cp: number): number => {
    if (cp > 0xffff) return 0;
    // The end codes are sorted by the OpenType specification.
    let seg = 0;
    let hi = segCount;
    while (seg < hi) {
      const mid = (seg + hi) >>> 1;
      if (endCode[mid]! < cp) seg = mid + 1;
      else hi = mid;
    }
    if (seg === segCount) return 0;
    if (startCode[seg]! > cp) return 0;
    if (idRangeOffset[seg] === 0) {
      return (cp + idDelta[seg]!) & 0xffff;
    }
    const glyphIdByteOffset =
      idRangeOffsetPos + seg * 2 + idRangeOffset[seg]! + (cp - startCode[seg]!) * 2;
    if (glyphIdByteOffset + 2 > raw.length) return 0;
    const peek = new BigEndianReader(raw, glyphIdByteOffset);
    const glyphId = peek.u16();
    if (glyphId === 0) return 0;
    return (glyphId + idDelta[seg]!) & 0xffff;
  };
}

function buildCmapFormat12(raw: Uint8Array, offset: number): (cp: number) => number {
  const r = new BigEndianReader(raw, offset);
  r.u16();
  r.u16();
  r.u32();
  r.u32();
  const numGroups = r.u32();

  if (!Number.isFinite(numGroups) || offset + 16 + numGroups * 12 > raw.length) {
    throw new Error('Truncated cmap groups');
  }
  const starts = new Uint32Array(numGroups);
  const ends = new Uint32Array(numGroups);
  const startGids = new Uint32Array(numGroups);
  for (let i = 0; i < numGroups; i++) {
    starts[i] = r.u32();
    ends[i] = r.u32();
    startGids[i] = r.u32();
  }

  return (cp: number): number => {
    let lo = 0;
    let hi = numGroups - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >>> 1;
      if (cp < starts[mid]!) hi = mid - 1;
      else if (cp > ends[mid]!) lo = mid + 1;
      else return startGids[mid]! + (cp - starts[mid]!);
    }
    return 0;
  };
}
