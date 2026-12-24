/**
 * Rows and columns that were inserted or deleted between two states of a sheet, so that one inserted
 * row is one difference and not a different cell in every row below it. Nothing recorded says so (the
 * file only has the result): it is worked out from the contents, and used only when it explains the
 * differences better than comparing by address does.
 */
import { MAX_COLS, MAX_ROWS } from '../model/address'

export type Axis = 'row' | 'col'
/** `at`: the first line, in the newer sheet when inserted, in the older one when deleted. */
export interface LineChange { axis: Axis; change: 'inserted' | 'deleted'; at: number; count: number }

/** Where the lines of the older sheet are in the newer one: stretches that stayed together, the last one without end. */
export class LineMove {
  constructor(private readonly runs: readonly { from: number; to: number; count: number }[]) {}
  private find(line: number, key: 'from' | 'to'): number {
    let lo = 0, hi = this.runs.length - 1
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (this.runs[mid][key] <= line) lo = mid; else hi = mid - 1 }
    return lo
  }
  /** -1: deleted. */
  now(line: number): number { const r = this.runs[this.find(line, 'from')]; return line >= r.from && line < r.from + r.count ? r.to + line - r.from : -1 }
  /** -1: inserted. */
  was(line: number): number { const r = this.runs[this.find(line, 'to')]; return line >= r.to && line < r.to + r.count ? r.from + line - r.to : -1 }
  /** Like Excel moves a range: past deleted lines to the next one there is. Null: all of it was deleted. */
  span(start: number, end: number): [number, number] | null {
    const a = this.find(start, 'from'), b = this.find(end, 'from'), first = this.runs[a], last = this.runs[b]
    const s = start < first.from ? first.to : start < first.from + first.count ? first.to + start - first.from : this.runs[a + 1]?.to ?? Infinity
    const e = end < last.from ? -1 : Math.min(last.to + end - last.from, last.to + last.count - 1)
    return e < s ? null : [s, e]
  }
  changes(axis: Axis): LineChange[] {
    const out: LineChange[] = []
    let from = 0, to = 0
    for (const r of this.runs) {
      if (r.from > from) out.push({ axis, change: 'deleted', at: from, count: r.from - from })
      if (r.to > to) out.push({ axis, change: 'inserted', at: to, count: r.to - to })
      from = r.from + r.count; to = r.to + r.count
    }
    return out
  }
}

/** One cell with contents: `hash` says what, whatever its address and the lines its formula names. */
export interface Mark { row: number; col: number; hash: number }
export interface Moves { rows?: LineMove; cols?: LineMove }

const mix = (a: number, b: number): number => { let h = Math.imul(a ^ (b + 0x9e3779b9 + (a << 6) + (a >>> 2)), 0x85ebca6b); h ^= h >>> 13; return Math.imul(h, 0xc2b2ae35) ^ (h >>> 16) }
export function hashText(s: string): number { let h = 0x811c9dc5; for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 0x01000193); return h }

/** Pairs of lines that belong together, in order. `alike` 0..1. */
type Pairs = [number, number][]
function weave(oldFrom: number, oldTo: number, nowFrom: number, nowTo: number, alike: (o: number, n: number) => number): Pairs {
  const a = oldTo - oldFrom, b = nowTo - nowFrom, w = b + 1, best = new Float32Array((a + 1) * w)
  // Lines without anything in common still go together rather than being deleted and inserted.
  const score = (i: number, j: number): number => alike(oldFrom + i, nowFrom + j) + 0.001
  for (let i = a - 1; i >= 0; i--) for (let j = b - 1; j >= 0; j--) best[i * w + j] = Math.max(best[(i + 1) * w + j + 1] + score(i, j), best[(i + 1) * w + j], best[i * w + j + 1])
  const out: Pairs = []
  for (let i = 0, j = 0; i < a && j < b;) {
    const here = best[i * w + j]
    if (Math.abs(here - (best[(i + 1) * w + j + 1] + score(i, j))) < 1e-6) out.push([oldFrom + i++, nowFrom + j++])
    else if (here === best[(i + 1) * w + j]) i++
    else j++
  }
  return out
}
const WEAVE = 40_000

/** The lines both have, by signature: equal ends, then lines that are there once in both, then by likeness. */
function matchLines(old: Float64Array, now: Float64Array, alikeIn: (gaps: [number, number, number, number][]) => (o: number, n: number) => number): Pairs {
  const out: Pairs = [], gaps: [number, number, number, number][] = [], todo: [number, number, number, number][] = [[0, old.length, 0, now.length]]
  while (todo.length) {
    let [a, b, c, d] = todo.pop()!
    while (a < b && c < d && old[a] === now[c]) out.push([a++, c++])
    while (a < b && c < d && old[b - 1] === now[d - 1]) out.push([--b, --d])
    if (a === b || c === d) continue
    const seen = new Map<number, number>()
    // Position in the older one; -1: more than once, or already used twice in the newer one.
    for (let i = a; i < b; i++) if (old[i]) seen.set(old[i], seen.has(old[i]) ? -1 : i)
    const once = new Map<number, number>()
    for (let j = c; j < d; j++) if (now[j] && (seen.get(now[j]) ?? -1) >= 0) once.set(now[j], once.has(now[j]) ? -1 : j)
    const anchors = longest([...once].filter(([, j]) => j >= 0).map(([sig, j]): [number, number] => [seen.get(sig)!, j]))
    if (!anchors.length) { gaps.push([a, b, c, d]); continue }
    let i = a, j = c
    for (const [x, y] of anchors) { todo.push([i, x, j, y]); out.push([x, y]); i = x + 1; j = y + 1 }
    todo.push([i, b, j, d])
  }
  const fine = gaps.filter(([a, b, c, d]) => (b - a) * (d - c) <= WEAVE)
  const alike = alikeIn(fine)
  for (const g of gaps) {
    const [a, b, c, d] = g
    if (fine.includes(g)) out.push(...weave(a, b, c, d, alike))
    else for (let i = 0; i < Math.min(b - a, d - c); i++) out.push([a + i, c + i])
  }
  return out.sort((x, y) => x[0] - y[0])
}
/** The longest part of these pairs (in the order of the newer side) that keeps the order of the older one. */
function longest(pairs: [number, number][]): [number, number][] {
  const tails: number[] = [], prev = new Int32Array(pairs.length)
  pairs.forEach(([o], i) => {
    let lo = 0, hi = tails.length
    while (lo < hi) { const mid = (lo + hi) >> 1; if (pairs[tails[mid]][0] < o) lo = mid + 1; else hi = mid }
    prev[i] = lo ? tails[lo - 1] : -1
    tails[lo] = i
  })
  const out: [number, number][] = []
  for (let i = tails.at(-1) ?? -1; i >= 0; i = prev[i]) out.push(pairs[i])
  return out.reverse()
}
/** Undefined: every line is where it was. */
function moveOf(pairs: Pairs, max: number): LineMove | undefined {
  const runs: { from: number; to: number; count: number }[] = []
  for (const [from, to] of pairs) {
    const last = runs.at(-1)
    if (last && last.from + last.count === from && last.to + last.count === to) last.count++
    else runs.push({ from, to, count: 1 })
  }
  // What comes behind the last common line was typed or cleared there.
  const last = runs.at(-1)
  if (!last || runs.every((r) => r.from === r.to)) return undefined
  last.count = max - Math.max(last.from, last.to)
  return new LineMove(runs)
}

/** How alike two columns are: the share of contents they have in common, of a sample of them. */
const SAMPLE = 64
function sketches(marks: readonly Mark[], count: number): number[][] {
  const sets = Array.from({ length: count }, () => new Set<number>())
  for (const m of marks) sets[m.col].add(mix(m.hash, 7) >>> 0)
  return sets.map((s) => { const all = Float64Array.from(s).sort(); return [...all.subarray(0, SAMPLE)] })
}
function common(a: number[], b: number[]): number {
  if (!a.length || !b.length) return a.length === b.length ? 0.4 : 0
  const size = Math.min(SAMPLE, Math.max(a.length, b.length))
  let i = 0, j = 0, both = 0, all = 0
  while (all < size && (i < a.length || j < b.length)) {
    if (a[i] === b[j]) { both++; i++; j++ } else if (j >= b.length || a[i] < b[j]) i++; else j++
    all++
  }
  return both / all
}

const lastOf = (marks: readonly Mark[], axis: Axis): number => { let n = 0; for (const m of marks) if (m[axis] >= n) n = m[axis] + 1; return n }
/** Cells that differ when lines are compared as `m` says, those of inserted and deleted lines among them. */
function differing(old: readonly Mark[], now: readonly Mark[], m: Moves): number {
  const at = new Map<number, number>()
  let n = 0
  for (const x of old) {
    const row = m.rows ? m.rows.now(x.row) : x.row, col = m.cols ? m.cols.now(x.col) : x.col
    if (row < 0 || col < 0) n++
    else at.set(row * MAX_COLS + col, x.hash)
  }
  for (const x of now) {
    const key = x.row * MAX_COLS + x.col, was = at.get(key)
    if (was === undefined) n++
    else { if (was !== x.hash) n++; at.delete(key) }
  }
  return n + at.size
}

function rowMove(old: readonly Mark[], now: readonly Mark[], cols: LineMove | undefined): LineMove | undefined {
  // Columns that are only in one of the two say nothing about the rows.
  const oldCol = (c: number) => (cols ? cols.now(c) : c), nowCol = (c: number) => (cols && cols.was(c) < 0 ? -1 : c)
  const signs = (marks: readonly Mark[], col: (c: number) => number): Float64Array => {
    const out = new Float64Array(lastOf(marks, 'row'))
    for (const m of marks) { const c = col(m.col); if (c >= 0) { const h = mix(m.hash, c + 1); out[m.row] += (h >>> 0) * 1024 + ((mix(h, c + 11) >>> 0) & 1023) } }
    return out
  }
  return moveOf(matchLines(signs(old, oldCol), signs(now, nowCol), (gaps) => {
    const rows = (marks: readonly Mark[], col: (c: number) => number, lo: 0 | 2): Map<number, Map<number, number>> => {
      const last = lo === 0 ? lastOf(old, 'row') : lastOf(now, 'row'), want = new Uint8Array(last), by = new Map<number, Map<number, number>>()
      for (const g of gaps) want.fill(1, g[lo], g[lo + 1])
      for (const m of marks) if (want[m.row]) { const c = col(m.col); if (c >= 0) { let r = by.get(m.row); if (!r) by.set(m.row, (r = new Map())); r.set(c, m.hash) } }
      return by
    }
    const was = rows(old, oldCol, 0), is = rows(now, nowCol, 2)
    return (o, n) => {
      const a = was.get(o), b = is.get(n)
      if (!a || !b) return a === b ? 0.4 : 0
      let same = 0
      for (const [c, h] of a) if (b.get(c) === h) same++
      return same / Math.max(a.size, b.size)
    }
  }), MAX_ROWS)
}
function colMove(old: readonly Mark[], now: readonly Mark[]): LineMove | undefined {
  const a = sketches(old, lastOf(old, 'col')), b = sketches(now, lastOf(now, 'col'))
  if (a.length * b.length > 1_000_000 || a.length === b.length && a.every((x, i) => common(x, b[i]) >= 0.5)) return undefined
  return moveOf(weave(0, a.length, 0, b.length, (i, j) => common(a[i], b[j])), MAX_COLS)
}

/** Lines inserted or deleted between the two; nothing when comparing by address says it as shortly. */
export function findMoves(old: readonly Mark[], now: readonly Mark[]): Moves {
  if (!old.length || !now.length) return {}
  const plain = differing(old, now, {})
  if (plain < 2) return {}
  const cols = colMove(old, now), tried: Moves[] = [{ rows: rowMove(old, now, undefined) }]
  if (cols) tried.push({ cols }, { cols, rows: rowMove(old, now, cols) })
  let best: Moves = {}, least = plain
  for (const m of tried) {
    if (!m.rows && !m.cols) continue
    const pieces = (m.rows?.changes('row').length ?? 0) + (m.cols?.changes('col').length ?? 0), n = differing(old, now, m)
    // Many pieces are more likely a sorted or rewritten sheet: they have to explain a lot.
    if (n < least && (pieces <= 20 || n * 2 < plain)) { best = m; least = n }
  }
  return best
}
