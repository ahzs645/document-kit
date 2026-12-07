// §17.3.1.24 `w:pBdr` — where a paragraph's rules stand: each `w:space` off the
// text on its own side, the side rules outside the indents and off a hanging
// first line (docs/ream-upstream.md, change 24).

import { describe, expect, it } from 'vitest';

import type { BorderItem } from '../../src/ream/layout/page-doc';
import { document, paragraph, section } from '../../src/model';
import { writeDocx } from '../../src/docx';
import { layOut, linesOf } from './engine';

const LEFT_MARGIN = 72;
const words = 'A made-up instruction long enough to run onto a second line and a third, so that its later lines '
  + 'hang under the first word of the first line the way a numbered step is set in a made-up manual.';

async function bordered(options: Parameters<typeof paragraph>[1]) {
  const docx = await writeDocx(
    document([
      section([paragraph('Before.'), paragraph(words, options), paragraph('After.')], {
        page: { paper: 'letter', margins: { top: 72, right: 72, bottom: 72, left: LEFT_MARGIN } },
      }),
    ]),
  );
  const page = layOut(docx).pages[0]!;
  const borders = page.commands.filter((c): c is BorderItem => c.type === 'border');
  return { borders, lines: linesOf(page) };
}

describe('a rule in the margin beside a paragraph', () => {
  it('stands its space and half its width left of a hanging first line', async () => {
    const { borders, lines } = await bordered({
      indent: { left: 13, hanging: 13 },
      borders: { left: { width: 2, color: '9a6b32', space: 7 } },
    });
    expect(borders).toHaveLength(1);
    const rule = borders[0]!;
    expect(rule.side).toBe('left');
    expect(rule.borderSizePt).toBeCloseTo(2, 2);
    // The first line starts at the margin (13 − 13); the rule's centre is 7 + 1 left of it.
    const first = lines.find((l) => l.text.startsWith('A made-up'))!;
    expect(first.x).toBeCloseTo(LEFT_MARGIN, 1);
    expect(rule.x).toBeCloseTo(LEFT_MARGIN - 7 - 1, 1);
    // It runs the height of the paragraph's lines, not a space's worth above and below them.
    const own = lines.filter((l) => !/^(Before|After)\./.test(l.text));
    expect(own.length).toBeGreaterThanOrEqual(3);
    const before = lines.find((l) => l.text === 'Before.')!;
    const after = lines.find((l) => l.text === 'After.')!;
    expect(rule.y).toBeGreaterThan(before.baselineY);
    expect(rule.y + rule.height).toBeLessThan(after.baselineY - 6);
    expect(rule.y).toBeLessThan(own[0]!.baselineY - 6);
    expect(rule.y + rule.height).toBeGreaterThan(own.at(-1)!.baselineY);
  });

  it('closes a box: the top and bottom rules reach the side rules, which run between them', async () => {
    const edge = { width: 1, color: '000000', space: 4 };
    const { borders } = await bordered({ borders: { top: edge, bottom: edge, left: edge, right: edge } });
    const side = (s: BorderItem['side']) => borders.find((b) => b.side === s)!;
    const left = side('left');
    const right = side('right');
    const top = side('top');
    const bottom = side('bottom');
    expect(left.x).toBeCloseTo(LEFT_MARGIN - 4 - 0.5, 1);
    expect(right.x).toBeCloseTo(612 - 72 + 4 + 0.5, 1);
    expect(top.x).toBeCloseTo(LEFT_MARGIN - 4 - 1, 1);
    expect(top.x + top.width).toBeCloseTo(612 - 72 + 4 + 1, 1);
    expect(bottom.width).toBeCloseTo(top.width, 3);
    expect(left.y).toBeCloseTo(top.y, 3);
    expect(left.y + left.height).toBeCloseTo(bottom.y + bottom.height, 3);
  });

  it('leaves a rule over a heading where it was', async () => {
    const { borders, lines } = await bordered({ borders: { top: { width: 0.6, color: 'dedfd9', space: 9 } } });
    const rule = borders[0]!;
    expect(rule.side).toBe('top');
    expect(rule.x).toBeCloseTo(LEFT_MARGIN, 1);
    expect(rule.width).toBeCloseTo(612 - 144, 1);
    expect(rule.y).toBeLessThan(lines.find((l) => l.text.startsWith('A made-up'))!.baselineY - 9);
  });
});
