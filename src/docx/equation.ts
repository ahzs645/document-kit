/** Display equations as Word's own mathematics (OMML), so they stay editable in Word. */
import {
  Math as WordMath,
  MathAngledBrackets,
  MathFraction,
  MathRadical,
  MathRoundBrackets,
  MathRun,
  MathSquareBrackets,
  MathSubScript,
  MathSubSuperScript,
  MathSuperScript,
  Paragraph,
  Tab,
  TabStopType,
  TextRun,
  type MathComponent,
} from 'docx'
import { parseEquation, type MathNode } from '../model/equation'
import type { EquationBlock } from '../model/types'
import type { WriterContext } from './context'
import { inlineChildren } from './inline'
import { bookmarked } from './bookmarks'
import { compact } from './paragraphs'
import { twips } from './units'

const write = (nodes: readonly MathNode[]): MathComponent[] =>
  nodes.map((node): MathComponent => {
    switch (node.type) {
      case 'run':
        return new MathRun(node.text)
      case 'fraction':
        return new MathFraction({ numerator: write(node.numerator), denominator: write(node.denominator) })
      case 'root':
        return new MathRadical({ children: write(node.body) })
      case 'group': {
        const children = write(node.body)
        if (node.open === '(') return new MathRoundBrackets({ children })
        return node.open === '[' ? new MathSquareBrackets({ children }) : new MathAngledBrackets({ children })
      }
      case 'script': {
        const children = write(node.base)
        if (node.sub && node.sup) return new MathSubSuperScript({ children, subScript: write(node.sub), superScript: write(node.sup) })
        return node.sub
          ? new MathSubScript({ children, subScript: write(node.sub) })
          : new MathSuperScript({ children, superScript: write(node.sup ?? []) })
      }
    }
  })

/** The equation centred on the text, its number at the right edge. */
export function writeEquation(block: EquationBlock, context: WriterContext, breakBefore: boolean): Paragraph {
  const math = new WordMath({ children: write(parseEquation(block.latex)) })
  const number = block.number === undefined ? [] : [new TextRun({ children: [new Tab()] }), ...bookmarked(block.bookmark, inlineChildren(block.number, context), context)]
  return new Paragraph(
    compact({
      pageBreakBefore: breakBefore || undefined,
      keepLines: true,
      frame: context.frame,
      tabStops: [
        { type: TabStopType.CENTER, position: twips(context.width / 2) },
        { type: TabStopType.RIGHT, position: twips(context.width) },
      ],
      children: [new TextRun({ children: [new Tab()] }), math, ...number],
    }),
  )
}
