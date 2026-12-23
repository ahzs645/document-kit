/**
 * Display equations: a small, named subset of LaTeX read into a tree that each writer draws in its own mathematics
 * (Word's OMML, MathML in the HTML). A command outside the subset is refused by name, never dropped.
 */

export type MathNode =
  | { type: 'run'; text: string; kind: 'variable' | 'number' | 'operator' | 'text' }
  | { type: 'fraction'; numerator: readonly MathNode[]; denominator: readonly MathNode[] }
  | { type: 'root'; body: readonly MathNode[] }
  | { type: 'group'; open: '(' | '[' | '⟨'; body: readonly MathNode[] }
  | { type: 'script'; base: readonly MathNode[]; sub?: readonly MathNode[]; sup?: readonly MathNode[] }

const LETTERS: Readonly<Record<string, string>> = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', lambda: 'λ', mu: 'μ', nu: 'ν', rho: 'ρ', sigma: 'σ',
  tau: 'τ', omega: 'ω', Delta: 'Δ', Sigma: 'Σ', Omega: 'Ω', infty: '∞',
}
const OPERATORS: Readonly<Record<string, string>> = {
  cdot: '·', times: '×', approx: '≈', le: '≤', leq: '≤', ge: '≥', geq: '≥', ne: '≠', neq: '≠', pm: '±', to: '→', propto: '∝',
}
const FUNCTIONS = new Set(['ln', 'log', 'exp', 'min', 'max'])
const SPACES: Readonly<Record<string, string>> = { ',': '\u2009', ';': '\u2005', ' ': ' ', quad: '\u2003' }
const CLOSERS = { '(': ')', '[': ']', '⟨': '⟩' } as const
type Opener = keyof typeof CLOSERS

const fail = (what: string): never => {
  throw new Error(`document-kit: equation: ${what}`)
}

/** Reads the kit's subset of LaTeX. Throws, naming the command or bracket, for anything it cannot write. */
export function parseEquation(latex: string): MathNode[] {
  const found = [...latex.matchAll(/\\[A-Za-z]+|\\.|\s+|\d+(?:\.\d+)?|[\s\S]/gu)].filter((match) => !/^\s+$/.test(match[0]))
  const tokens = found.map((match) => match[0])
  let at = 0
  const opener = (token: string | undefined): Opener | undefined =>
    token === '(' || token === '[' ? token : token === '\\langle' ? '⟨' : undefined
  const closer = (token: string | undefined) => (token === '\\rangle' ? '⟩' : token)

  const list = (until?: string): MathNode[] => {
    const out: MathNode[] = []
    for (;;) {
      const token = tokens[at]
      if (token === undefined) return until === undefined ? out : fail(`"${until}" is missing`)
      if (until !== undefined && (token === until || (until !== '}' && closer(token) === until))) {
        at += 1
        return out
      }
      out.push(scripted())
    }
  }
  const argument = (command: string): MathNode[] => {
    if (tokens[at] === undefined) return fail(`${command} needs an argument`)
    if (tokens[at] !== '{') return [atom()]
    at += 1
    return list('}')
  }
  /** Text in braces, spaces kept: read from the source, since spaces are not tokens. */
  const words = (command: string): string => {
    if (tokens[at] !== '{') return fail(`${command} needs text in braces`)
    const open = found[at]!.index
    while (tokens[at] !== '}') {
      if (tokens[at] === undefined) return fail('"}" is missing')
      at += 1
    }
    at += 1
    return latex.slice(open + 1, found[at - 1]!.index)
  }
  const scripted = (): MathNode => {
    const base = atom()
    let sub: MathNode[] | undefined, sup: MathNode[] | undefined
    while (tokens[at] === '_' || tokens[at] === '^') {
      const mark = tokens[at]!
      at += 1
      if (mark === '_' ? sub : sup) return fail(`two "${mark}" on one symbol`)
      if (mark === '_') sub = argument('_')
      else sup = argument('^')
    }
    return sub || sup ? { type: 'script', base: [base], ...(sub ? { sub } : {}), ...(sup ? { sup } : {}) } : base
  }
  const atom = (): MathNode => {
    const token = tokens[at]
    if (token === undefined) return fail('a symbol is missing')
    at += 1
    if (token === '\\left' || token === '\\right') {
      if (token === '\\right') return fail('\\right without \\left')
      const open = opener(tokens[at]) ?? fail(`\\left ${tokens[at] ?? ''} is not supported`)
      at += 1
      const body: MathNode[] = []
      while (tokens[at] !== '\\right') {
        if (tokens[at] === undefined) return fail('\\right is missing')
        body.push(scripted())
      }
      at += 1
      if (closer(tokens[at]) !== CLOSERS[open]) return fail(`\\left ${open} is closed by ${tokens[at] ?? 'nothing'}`)
      at += 1
      return { type: 'group', open, body }
    }
    const open = opener(token)
    if (open) return { type: 'group', open, body: list(CLOSERS[open]) }
    if (token === '{') return fail('a bare { group is not supported: give it to a command, ^ or _')
    if (['}', ')', ']', '\\rangle', '_', '^', '&', '$', '#', '%', '~'].includes(token)) return fail(`unexpected ${token}`)
    if (token === '\\frac') return { type: 'fraction', numerator: argument(token), denominator: argument(token) }
    if (token === '\\sqrt') return { type: 'root', body: argument(token) }
    if (token === '\\text' || token === '\\mathrm') return { type: 'run', kind: 'text', text: words(token) }
    if (token.startsWith('\\')) {
      const name = token.slice(1)
      if (Object.hasOwn(LETTERS, name)) return { type: 'run', kind: name === 'infty' ? 'number' : 'variable', text: LETTERS[name]! }
      if (Object.hasOwn(OPERATORS, name)) return { type: 'run', kind: 'operator', text: OPERATORS[name]! }
      if (FUNCTIONS.has(name)) return { type: 'run', kind: 'text', text: name }
      if (Object.hasOwn(SPACES, name)) return { type: 'run', kind: 'text', text: SPACES[name]! }
      return fail(`${token} is not supported`)
    }
    if (/^\d/.test(token)) return { type: 'run', kind: 'number', text: token }
    if (token === '-') return { type: 'run', kind: 'operator', text: '−' }
    return { type: 'run', kind: /\p{L}/u.test(token) ? 'variable' : 'operator', text: token }
  }
  const nodes = list()
  return nodes.length ? nodes : fail('it is empty')
}

export const closingBracket = (open: Opener): string => CLOSERS[open]
