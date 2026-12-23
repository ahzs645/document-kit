// An SVG read into the primitives an EMF or WMF picture is drawn from (core/metafile/svg.ts, a document-kit addition).

import { describe, expect, it } from 'vitest';

import type { PicturePath, PictureText } from '../../src/ream/core/metafile/picture';
import { isSvg, parsePathData, parseTransform, readSvg } from '../../src/ream/core/metafile/svg';

const svg = (body: string, attrs = 'viewBox="0 0 200 100"') =>
  new TextEncoder().encode(`<?xml version="1.0"?>\n<!-- a chart -->\n<svg xmlns="http://www.w3.org/2000/svg" ${attrs}>${body}</svg>`);

const paths = (bytes: Uint8Array) => readSvg(bytes).prims.filter((p): p is PicturePath => p.kind === 'path');
const texts = (bytes: Uint8Array) => readSvg(bytes).prims.filter((p): p is PictureText => p.kind === 'text');

describe('isSvg', () => {
  it('knows an SVG past its prolog, and nothing else', () => {
    expect(isSvg(svg(''))).toBe(true);
    expect(isSvg(new TextEncoder().encode('﻿<svg/>'))).toBe(true);
    expect(isSvg(new TextEncoder().encode('<html><svg/></html>'))).toBe(false);
    expect(isSvg(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0, 0, 0, 0]))).toBe(false);
  });
});

describe('path data', () => {
  it('reads absolute and relative lines, closes, and repeats a command', () => {
    const [sub] = parsePathData('M10 10 l 5 0 0 5 H0 V0z');
    expect(sub).toEqual([
      { op: 'move', x: 10, y: 10 },
      { op: 'line', x: 15, y: 10 },
      { op: 'line', x: 15, y: 15 },
      { op: 'line', x: 0, y: 15 },
      { op: 'line', x: 0, y: 0 },
      { op: 'close' },
    ]);
  });

  it('raises a quadratic to the cubic that draws it', () => {
    const [sub] = parsePathData('M0 0 Q 30 30 60 0');
    expect(sub![1]).toEqual({ op: 'cubic', x1: 20, y1: 20, x2: 40, y2: 20, x: 60, y: 0 });
  });

  it('draws an arc through its end point, flags written together', () => {
    // A half circle of radius 10 from (0,10) to (20,10), sweeping through the top (y down: through y = 0).
    const [sub] = parsePathData('M0 10 a10 10 0 0120 0');
    const last = sub![sub!.length - 1]!;
    expect(last.op).toBe('cubic');
    if (last.op === 'cubic') {
      expect(last.x).toBeCloseTo(20, 6);
      expect(last.y).toBeCloseTo(10, 6);
    }
    const ys = sub!.flatMap((s) => (s.op === 'cubic' ? [s.y] : []));
    expect(Math.min(...ys)).toBeCloseTo(0, 6);
  });
});

describe('transforms', () => {
  it('composes a list left to right', () => {
    const m = parseTransform('translate(10 20) scale(2)');
    expect(m).toEqual([2, 0, 0, 2, 10, 20]);
    const r = parseTransform('rotate(90 5 5)');
    // (10, 5) turns about (5, 5) to (5, 10).
    expect(r[0] * 10 + r[2] * 5 + r[4]).toBeCloseTo(5, 9);
    expect(r[1] * 10 + r[3] * 5 + r[5]).toBeCloseTo(10, 9);
  });
});

describe('readSvg', () => {
  it('takes its box from the viewBox, or from its size', () => {
    expect(readSvg(svg('', 'viewBox="5 6 200 100" width="400"'))).toMatchObject({ left: 5, top: 6, width: 200, height: 100 });
    expect(readSvg(svg('', 'width="320" height="80"'))).toMatchObject({ left: 0, top: 0, width: 320, height: 80 });
  });

  it('draws shapes in their group’s transform, with inherited paint', () => {
    const [rect, line] = paths(
      svg('<g transform="translate(10 5)" fill="#3366cc" stroke="black"><rect width="20" height="10" stroke="none"/><line x1="0" y1="0" x2="10" y2="0" stroke-width="2"/></g>'),
    );
    expect(rect!.fillColorHex).toBe('3366CC');
    expect(rect!.stroke).toBeUndefined();
    expect(rect!.paths[0]!.segments[2]).toEqual({ op: 'line', x: 30, y: 15 });
    // A line has no inside to fill.
    expect(line!.fillColorHex).toBeUndefined();
    expect(line!.stroke).toMatchObject({ colorHex: '000000', widthPt: 2 });
  });

  it('lets a style declaration win over a presentation attribute, and reads rgb() and named colours', () => {
    const [a, b] = paths(svg('<rect width="5" height="5" fill="red" style="fill: rgb(0, 128, 255)"/><circle r="3" fill="teal"/>'));
    expect(a!.fillColorHex).toBe('0080FF');
    expect(b!.fillColorHex).toBe('008080');
  });

  it('composites a translucent paint over white paper, and leaves out what cannot be seen', () => {
    const drawn = paths(
      svg('<rect width="5" height="5" fill="#000" fill-opacity="0.25"/><g opacity="0.5"><rect width="5" height="5" fill="#ff0000"/></g><rect width="5" height="5" fill="#000" opacity="0"/><rect width="5" height="5" display="none"/>'),
    );
    expect(drawn.map((p) => p.fillColorHex)).toEqual(['BFBFBF', 'FF8080']);
  });

  it('scales stroke widths and dashes by the transform', () => {
    const [line] = paths(svg('<line x2="10" stroke="#000" stroke-width="1.5" stroke-dasharray="4 2" transform="scale(2)"/>'));
    expect(line!.stroke).toMatchObject({ widthPt: 3, dash: [8, 4] });
  });

  it('reads text at its baseline, anchored, with tspans that move the pen', () => {
    const [title, tick, second] = texts(
      svg('<text x="100" y="20" text-anchor="middle" font-size="14" font-weight="700" fill="#222">Mean annual temperature</text><text x="10" y="90" font-size="10"><tspan x="10" dy="0.5em">2041–2070</tspan><tspan x="60">2071–2100</tspan></text>'),
    );
    expect(title).toMatchObject({ text: 'Mean annual temperature', x: 100, y: 20, alignH: 'center', alignBaseline: true, sizeLu: 14, bold: true, colorHex: '222222' });
    expect(tick).toMatchObject({ text: '2041–2070', x: 10, y: 95, alignH: 'left', sizeLu: 10 });
    expect(second).toMatchObject({ text: '2071–2100', x: 60, y: 95 });
  });

  it('carries a line on through a tspan that only shifts or restyles it', () => {
    const [label, ...others] = texts(
      svg('<text transform="translate(50 20) rotate(-90)" font-size="8" text-anchor="middle">B (µg/m<tspan dy="-3" font-size="6">3</tspan><tspan dy="3">)</tspan> <tspan font-style="italic">n</tspan> = 4</text>'),
    );
    expect(others).toEqual([]);
    expect(label).toMatchObject({ text: 'B (µg/m', x: 50, y: 20, alignH: 'center', escapement: 900, sizeLu: 8 });
    expect(label!.rest!.map((p) => [p.text, p.dropLu, p.sizeLu, p.italic === true])).toEqual([
      ['3', -3, 6, false],
      [') ', 0, 8, false],
      ['n', 0, 8, true],
      [' = 4', 0, 8, false],
    ]);
  });

  it('turns rotated text by its escapement', () => {
    const [label] = texts(svg('<text transform="rotate(-90)" x="-50" y="12">°C</text>'));
    expect(label!.escapement).toBe(900);
    expect(label!.x).toBeCloseTo(12, 6);
    expect(label!.y).toBeCloseTo(50, 6);
  });

  it('places a nested svg by its viewport and viewBox', () => {
    const [rect] = paths(svg('<svg x="100" y="0" width="100" height="100" viewBox="0 0 10 10"><rect width="10" height="10" fill="#000"/></svg>'));
    expect(rect!.paths[0]!.segments[0]).toEqual({ op: 'move', x: 100, y: 0 });
    expect(rect!.paths[0]!.segments[2]).toEqual({ op: 'line', x: 200, y: 100 });
  });

  it('paints a gradient in its first stop and names what it left out', () => {
    const picture = readSvg(
      svg('<defs><linearGradient id="g"><stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff"/></linearGradient></defs><rect width="5" height="5" fill="url(#g)" clip-path="url(#c)"/><use href="#x"/>'),
    );
    expect((picture.prims[0] as PicturePath).fillColorHex).toBe('FF0000');
    expect(picture.skipped).toEqual(expect.arrayContaining(['gradient or pattern (painted in one colour)', 'clip-path', 'use']));
  });
});
