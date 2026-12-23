// A figure given as SVG (with a PNG for readers that take none) stays vectors in every output: Office's SVG
// extension in the Word file, paths and text in the PDF and the page pictures, an SVG image in the HTML.

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import type { LaidOutPage, ShapeItem, TextLineItem } from '../../src/ream/layout/page-doc';
import { document, figure, figureGrid, image, section } from '../../src/model';
import { writeDocx } from '../../src/docx';
import { writeHtml } from '../../src/html';
import { createFontProvider, docxToPdf } from '../../src/layout';
import { makePng } from '../docx/helpers';
import { layOut, linesOf } from './engine';
import { pageDrawings, pdfObjects } from './pdf';
import { diskLoader } from './sample';

const CHART = `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200" viewBox="0 0 400 200">
  <rect width="400" height="200" fill="#ffffff"/>
  <path d="M40 150 L120 120 L200 100 L280 70 L360 40 L360 80 L280 110 L200 130 L120 150 L40 170 Z" fill="#2f6f9f" fill-opacity="0.2"/>
  <polyline points="40,160 120,135 200,115 280,90 360,60" fill="none" stroke="#2f6f9f" stroke-width="2"/>
  <text x="200" y="20" text-anchor="middle" font-size="14">Warming by period</text>
</svg>`;

const svgDocument = () =>
  document([
    section([
      figure(image(makePng(800, 400), { svg: CHART, width: 400, height: 200 }), {
        caption: { text: 'A vector chart.' },
      }),
    ]),
  ]);

const shapes = (page: LaidOutPage) => page.commands.filter((c): c is ShapeItem => c.type === 'shape');

describe('an SVG figure', () => {
  it('is written with Office’s SVG extension, its PNG as the fallback', async () => {
    const files = unzipSync(await writeDocx(svgDocument()));
    const xml = strFromU8(files['word/document.xml']!);
    expect(xml).toMatch(/<asvg:svgBlip [^>]*r:embed="[^"]+"/);
    const media = Object.keys(files).filter((name) => name.startsWith('word/media/'));
    expect(media.some((name) => name.endsWith('.svg'))).toBe(true);
    expect(media.some((name) => name.endsWith('.png'))).toBe(true);
  });

  it('is laid out as paths and text, not a picture', async () => {
    const page = layOut(await writeDocx(svgDocument())).pages[0]!;
    expect(page.commands.some((c) => c.type === 'image')).toBe(false);
    const fills = shapes(page).map((s) => s.shape.fillColorHex);
    // The translucent band, over white paper.
    expect(fills).toContain('D5E2EC');
    expect(shapes(page).some((s) => s.shape.stroke?.colorHex === '2F6F9F')).toBe(true);
    expect(linesOf(page).map((l) => l.text)).toContain('Warming by period');
  });

  it('is drawn in the PDF without an image', async () => {
    const { bytes } = await docxToPdf(await writeDocx(svgDocument()), { fonts: createFontProvider(diskLoader) });
    expect(pdfObjects(bytes).some((o) => /\/Subtype \/Image/.test(o.dict))).toBe(false);
    const drawing = pageDrawings(bytes)[0]!;
    // The line's stroke colour and some curve-free path painting.
    expect(drawing).toMatch(/0\.18\d* 0\.43\d* 0\.62\d* RG/);
    expect(drawing).toMatch(/ l\b/);
  });

  const LABELLED = `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="200" viewBox="0 0 200 200">
  <text transform="translate(20 100) rotate(-90)" text-anchor="middle" font-size="10">Mass (µg/m<tspan dy="-4" font-size="7">3</tspan><tspan dy="4">)</tspan></text>
</svg>`;
  const labelled = image(makePng(400, 400), { svg: LABELLED, width: 200, height: 200 });

  it('sets a superscript after the text it follows, along the turned label', async () => {
    const page = layOut(await writeDocx(document([section([figure(labelled)])]))).pages[0]!;
    const parts = page.commands.filter((c): c is TextLineItem => c.type === 'line' && c.rotationDeg === 90);
    const [first, raised, last] = parts;
    expect(parts).toHaveLength(3);
    // Up the page along the label, and the superscript 4 units to its left.
    expect(first!.baselineY - raised!.baselineY).toBeCloseTo(first!.line.contentWidthPt, 1);
    expect(raised!.baselineY - last!.baselineY).toBeCloseTo(raised!.line.contentWidthPt, 1);
    expect(last!.originX - raised!.originX).toBeCloseTo(3, 1);
    expect(last!.originX).toBeCloseTo(first!.originX, 3);
  });

  it('keeps a turned label turned in a grid of figures', async () => {
    const grid = document([section([figureGrid([{ image: labelled }, { image: labelled }], 2)])]);
    const { bytes } = await docxToPdf(await writeDocx(grid), { fonts: createFontProvider(diskLoader) });
    // Three parts of a label in each of two pictures, a quarter turn each.
    expect(pageDrawings(bytes)[0]!.match(/^0 1 -1 0 \S+ \S+ Tm$/gm)).toHaveLength(6);
  });

  it('is an SVG image in the HTML', () => {
    const html = writeHtml(svgDocument());
    expect(html).toContain('src="data:image/svg+xml;base64,');
    expect(html).not.toContain('data:image/png;base64,');
  });
});
