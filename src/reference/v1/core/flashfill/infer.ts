/**
 * Flash Fill inference (pure). Learns a string program from examples and applies it to new rows.
 *
 * A program is a concatenation of atoms:
 *   const          literal text (", ", "@corp.com", ...)
 *   cell           a whole input column, optionally case-changed (lower/UPPER/Proper)
 *   tok            the n-th word or number of a column (counted from the start or the end),
 *                  optionally only its first/last characters (initials) and case-changed
 *   span           the original text from one token to another ("everything after the first word")
 *   sub            characters at fixed positions (from the start or end) — phone/ID reformatting
 *   delim          text before/after the first/last delimiter ("after @", "before the last .")
 *
 * The first example's output is segmented every possible way (a DAG of atoms); the cheapest
 * programs (fewer, more general atoms) are enumerated with a k-best search and checked against
 * the other examples. The cheapest consistent program wins.
 */

export type CaseTf = 'same' | 'lower' | 'upper' | 'proper'
type TokKind = 'word' | 'num'

export type Atom =
  | { k: 'const'; s: string }
  | { k: 'cell'; c: number; tf: CaseTf }
  | { k: 'tok'; c: number; kind: TokKind; i: number; tf: CaseTf; part?: { from: 'start' | 'end'; len: number } }
  | { k: 'span'; c: number; kind: TokKind; a: number; b: number; tf: CaseTf }
  | { k: 'sub'; c: number; a: number; len: number; fromEnd: boolean }
  /** Text before/after the first/last occurrence of a delimiter character (e.g. after "@"). */
  | { k: 'delim'; c: number; d: string; which: 'first' | 'last'; side: 'before' | 'after'; tf: CaseTf }

export interface FlashFillProgram {
  atoms: Atom[]
  cost: number
}

export interface FlashFillExample {
  inputs: string[]
  output: string
}

interface Tok {
  s: number
  e: number
  text: string
}

const RE: Record<TokKind, RegExp> = {
  word: /[\p{L}\p{N}]+(?:['’][\p{L}]+)*/gu,
  num: /\p{N}+/gu
}

const tokCache = new Map<string, Record<TokKind, Tok[]>>()
function tokens(s: string): Record<TokKind, Tok[]> {
  let t = tokCache.get(s)
  if (!t) {
    const run = (re: RegExp): Tok[] => [...s.matchAll(re)].map((m) => ({ s: m.index!, e: m.index! + m[0].length, text: m[0] }))
    t = { word: run(RE.word), num: run(RE.num) }
    if (tokCache.size > 5000) tokCache.clear()
    tokCache.set(s, t)
  }
  return t
}

function proper(s: string): string {
  return s.toLowerCase().replace(/(^|[^\p{L}'’])(\p{L})/gu, (_, a: string, b: string) => a + b.toUpperCase())
}

function applyCase(s: string, tf: CaseTf): string {
  switch (tf) {
    case 'lower': return s.toLowerCase()
    case 'upper': return s.toUpperCase()
    case 'proper': return proper(s)
    default: return s
  }
}

function pick<T>(xs: T[], i: number): T | undefined {
  return i >= 0 ? xs[i] : xs[xs.length + i]
}

/** Evaluate one atom on a row; undefined when it does not apply (e.g. token index out of range). */
export function evalAtom(a: Atom, inputs: string[]): string | undefined {
  switch (a.k) {
    case 'const':
      return a.s
    case 'cell': {
      const v = inputs[a.c]
      return v === undefined || v === '' ? undefined : applyCase(v, a.tf)
    }
    case 'tok': {
      const src = inputs[a.c] ?? ''
      const t = pick(tokens(src)[a.kind], a.i)
      if (!t) return undefined
      let s = t.text
      if (a.part) {
        if (a.part.len > s.length) return undefined
        s = a.part.from === 'start' ? s.slice(0, a.part.len) : s.slice(s.length - a.part.len)
      }
      return applyCase(s, a.tf)
    }
    case 'span': {
      const src = inputs[a.c] ?? ''
      const ts = tokens(src)[a.kind]
      const x = pick(ts, a.a)
      const y = pick(ts, a.b)
      if (!x || !y || y.e <= x.s) return undefined
      return applyCase(src.slice(x.s, y.e), a.tf)
    }
    case 'sub': {
      const src = inputs[a.c] ?? ''
      const start = a.fromEnd ? src.length - a.a : a.a
      if (start < 0 || start + a.len > src.length) return undefined
      return src.slice(start, start + a.len)
    }
    case 'delim': {
      const src = inputs[a.c] ?? ''
      const at = a.which === 'first' ? src.indexOf(a.d) : src.lastIndexOf(a.d)
      if (at < 0) return undefined
      const s = a.side === 'before' ? src.slice(0, at) : src.slice(at + a.d.length)
      return s === '' ? undefined : applyCase(s, a.tf)
    }
  }
}

export function applyFlashFill(p: FlashFillProgram, inputs: string[]): string | null {
  let out = ''
  for (const a of p.atoms) {
    const s = evalAtom(a, inputs)
    if (s === undefined) return null
    out += s
  }
  return out
}

const TFS: CaseTf[] = ['same', 'lower', 'upper', 'proper']
const tfCost = (tf: CaseTf) => (tf === 'same' ? 0 : 0.2)

/** Distance of an index from the end it is counted from (0 = first / last), as a tie-breaker. */
const dist = (i: number) => 0.01 * (i >= 0 ? i : -i - 1)

/**
 * Cost model: references to the input are cheap, literal letters/digits are expensive (they are
 * usually data, not formatting), separators are cheap. Lower cost = more general program.
 */
function atomCost(a: Atom): number {
  switch (a.k) {
    case 'const': {
      let c = 0.5
      for (const ch of a.s) c += /[\p{L}\p{N}]/u.test(ch) ? 1.5 : 0.2
      return c
    }
    case 'cell': return 0.6 + tfCost(a.tf)
    case 'tok': return 0.6 + tfCost(a.tf) + (a.kind === 'num' ? 0.05 : 0) + (a.part ? (a.part.len === 1 ? 0.2 : 0.4 + 0.03 * a.part.len) : 0) + dist(a.i)
    case 'span': return 0.9 + tfCost(a.tf) + (a.kind === 'num' ? 0.05 : 0) + dist(a.a) + dist(a.b)
    case 'delim': return 0.75 + tfCost(a.tf) + (a.which === 'last' ? 0.02 : 0) + (/\s/.test(a.d) ? 0.05 : 0)
    case 'sub': return 1.4 + 0.01 * a.len + (a.fromEnd ? 0.05 : 0)
  }
}

/** Every atom that produces exactly `seg` from these inputs. */
function atomsFor(seg: string, inputs: string[]): Atom[] {
  const out: Atom[] = []
  const lowSeg = seg.toLowerCase()
  inputs.forEach((src, c) => {
    if (!src) return
    for (const tf of TFS) if (applyCase(src, tf) === seg) out.push({ k: 'cell', c, tf })
    const all = tokens(src)
    for (const kind of ['word', 'num'] as TokKind[]) {
      const ts = all[kind]
      if (kind === 'num' && ts.length === all.word.length && ts.every((t, i) => t.s === all.word[i].s && t.e === all.word[i].e)) continue
      const n = ts.length
      ts.forEach((t, i) => {
        // whole token
        if (t.text.toLowerCase() === lowSeg) {
          for (const tf of TFS) {
            if (applyCase(t.text, tf) !== seg) continue
            out.push({ k: 'tok', c, kind, i, tf })
            out.push({ k: 'tok', c, kind, i: i - n, tf })
          }
        }
        // prefix / suffix of a token (initials, last digits)
        if (seg.length < t.text.length) {
          for (const from of ['start', 'end'] as const) {
            const part = from === 'start' ? t.text.slice(0, seg.length) : t.text.slice(t.text.length - seg.length)
            if (part.toLowerCase() !== lowSeg || (from === 'end' && seg.length < 2)) continue
            for (const tf of TFS) {
              if (applyCase(part, tf) !== seg) continue
              out.push({ k: 'tok', c, kind, i, tf, part: { from, len: seg.length } })
              out.push({ k: 'tok', c, kind, i: i - n, tf, part: { from, len: seg.length } })
            }
          }
        }
      })
      // spans of 2+ tokens
      for (let a = 0; a < n; a++) {
        for (let b = a + 1; b < n; b++) {
          const text = src.slice(ts[a].s, ts[b].e)
          if (text.length > seg.length) break
          if (text.toLowerCase() !== lowSeg) continue
          for (const tf of TFS) {
            if (applyCase(text, tf) !== seg) continue
            for (const ai of [a, a - n]) for (const bi of [b, b - n]) out.push({ k: 'span', c, kind, a: ai, b: bi, tf })
          }
        }
      }
    }
    // text around a delimiter character
    const delims = new Set([...src].filter((ch) => !/[\p{L}\p{N}]/u.test(ch)))
    for (const d of delims) {
      for (const which of ['first', 'last'] as const) {
        const at = which === 'first' ? src.indexOf(d) : src.lastIndexOf(d)
        if (which === 'last' && at === src.indexOf(d)) continue
        for (const side of ['before', 'after'] as const) {
          const part = side === 'before' ? src.slice(0, at) : src.slice(at + 1)
          if (part.toLowerCase() !== lowSeg) continue
          for (const tf of TFS) if (applyCase(part, tf) === seg) out.push({ k: 'delim', c, d, which, side, tf })
        }
      }
    }
    // fixed character positions (only for short digit/letter chunks, to keep the search small)
    if (seg.length >= 2 && seg.length <= 12 && /^[\p{L}\p{N}]+$/u.test(seg)) {
      let from = src.indexOf(seg)
      let hits = 0
      while (from >= 0 && hits < 3) {
        out.push({ k: 'sub', c, a: from, len: seg.length, fromEnd: false })
        out.push({ k: 'sub', c, a: src.length - from, len: seg.length, fromEnd: true })
        from = src.indexOf(seg, from + 1)
        hits++
      }
    }
  })
  out.push({ k: 'const', s: seg })
  return out
}

interface Partial {
  cost: number
  atoms: Atom[]
}

/** k-best programs producing `output` from `inputs` (cheapest first). */
function candidates(ex: FlashFillExample, k: number): FlashFillProgram[] {
  const s = ex.output
  const n = s.length
  // edges[i] = atoms covering s[i..j)
  const edges: { j: number; atom: Atom; cost: number }[][] = Array.from({ length: n }, () => [])
  for (let i = 0; i < n; i++) {
    for (let j = i + 1; j <= n; j++) {
      for (const atom of atomsFor(s.slice(i, j), ex.inputs)) edges[i].push({ j, atom, cost: atomCost(atom) })
    }
  }
  const best: Partial[][] = new Array(n + 1)
  best[n] = [{ cost: 0, atoms: [] }]
  for (let i = n - 1; i >= 0; i--) {
    const list: Partial[] = []
    for (const e of edges[i]) {
      for (const rest of best[e.j]) {
        // adjacent constants are one constant
        if (e.atom.k === 'const' && rest.atoms[0]?.k === 'const') continue
        list.push({ cost: e.cost + rest.cost, atoms: [e.atom, ...rest.atoms] })
      }
    }
    list.sort((a, b) => a.cost - b.cost)
    best[i] = list.slice(0, k)
  }
  return best[0].map((p) => ({ atoms: p.atoms, cost: p.cost }))
}

/** True when the program uses the inputs at all (a constant output is not a pattern). */
function usesInput(p: FlashFillProgram): boolean {
  return p.atoms.some((a) => a.k !== 'const')
}

/**
 * Learn a program consistent with every example, or null. Examples with empty outputs are
 * ignored. `rows` (optional) are the inputs to fill; programs that fail on fewer of them win ties.
 */
export function inferFlashFill(examples: FlashFillExample[], rows: string[][] = []): FlashFillProgram | null {
  const r = inferFlashFillDetailed(examples, rows)
  return r.ambiguous ? null : r.program
}

/** Programs whose cost is this close to the best are "top candidates" for the ambiguity check. */
const RIVAL_MARGIN = 0.12

/**
 * Like inferFlashFill, but also reports ambiguity: with two or more examples, when the top
 * consistent programs produce different text for some row to fill, guessing would silently pick
 * one interpretation — Flash Fill then fills nothing. (With a single example Excel guesses too.)
 * Every example is always satisfied by the returned program; none are discarded.
 */
export function inferFlashFillDetailed(examples: FlashFillExample[], rows: string[][] = []): { program: FlashFillProgram | null; ambiguous: boolean } {
  const exs = examples.filter((e) => e.output !== '')
  if (!exs.length) return { program: null, ambiguous: false }
  const consistent = new Map<string, FlashFillProgram>()
  // Seed with each example in turn (shortest output first keeps the search small).
  const seeds = [...exs].sort((a, b) => a.output.length - b.output.length)
  let winner: FlashFillProgram | null = null
  let winnerScore = Infinity
  for (const seed of seeds.slice(0, 3)) {
    let found = 0
    // Long outputs make the segment DAG large; keep fewer partial programs per position.
    const n = seed.output.length
    if (n > 200) continue
    for (const p of candidates(seed, n <= 30 ? 300 : n <= 60 ? 80 : 24)) {
      if (!usesInput(p)) continue
      if (!exs.every((e) => applyFlashFill(p, e.inputs) === e.output)) continue
      consistent.set(describeProgram(p), p)
      // Among the cheapest consistent programs, prefer one that also works on the rows to fill.
      const failures = rows.reduce((n, r) => n + (applyFlashFill(p, r) === null ? 1 : 0), 0)
      const score = p.cost + failures * 0.5
      if (score < winnerScore) {
        winner = p
        winnerScore = score
      }
      if (++found >= 8) break
    }
    if (winner && exs.length < 2) break
  }
  if (!winner) return { program: null, ambiguous: false }
  if (exs.length >= 2) {
    const best = winner
    for (const rival of consistent.values()) {
      if (rival === best || rival.cost > best.cost + RIVAL_MARGIN) continue
      for (const r of rows) {
        const a = applyFlashFill(best, r)
        const b = applyFlashFill(rival, r)
        if (a !== null && b !== null && a !== b) return { program: best, ambiguous: true }
      }
    }
  }
  return { program: winner, ambiguous: false }
}

/** Human-readable description of a program (for tests / debugging). */
export function describeProgram(p: FlashFillProgram): string {
  return p.atoms.map((a) => {
    switch (a.k) {
      case 'const': return JSON.stringify(a.s)
      case 'cell': return `col${a.c}${a.tf === 'same' ? '' : ':' + a.tf}`
      case 'tok': return `${a.kind}[${a.i}]@${a.c}${a.part ? `.${a.part.from}${a.part.len}` : ''}${a.tf === 'same' ? '' : ':' + a.tf}`
      case 'span': return `span[${a.a}..${a.b}]@${a.c}${a.tf === 'same' ? '' : ':' + a.tf}`
      case 'sub': return `sub(${a.fromEnd ? '-' : ''}${a.a},${a.len})@${a.c}`
      case 'delim': return `${a.side}(${a.which} ${JSON.stringify(a.d)})@${a.c}${a.tf === 'same' ? '' : ':' + a.tf}`
    }
  }).join(' + ')
}

/**
 * Whether an example's output mostly comes from its own inputs (data) rather than literal text
 * (a header row such as "Full Name" -> "First" is mostly literal).
 */
export function derivedFromInputs(ex: FlashFillExample): boolean {
  const p = inferFlashFillDetailed([ex]).program
  if (!p) return false
  const alnum = (s: string) => (s.match(/[\p{L}\p{N}]/gu) ?? []).length
  const literal = p.atoms.reduce((n, a) => n + (a.k === 'const' ? alnum(a.s) : 0), 0)
  return literal * 2 < alnum(ex.output)
}
