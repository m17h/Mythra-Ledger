/**
 * Shared per-range caches for lookup and criteria functions.
 *
 * One entry per referenced rectangle (sheet + bounds). An entry lazily holds:
 *  - an exact-match index (MATCH, XLOOKUP, VLOOKUP exact): text / boolean / error keys -> positions
 *    and a sorted numeric index; every candidate is verified with lookupEquals, so the result is
 *    exactly the linear scan's (numbers match within numEq's relative tolerance, not by rounding)
 *  - `values`: a snapshot of the scanned cells (binary-search lookups without re-reading)
 *  - criteria indexes: positions per text / boolean / error key and a sorted numeric index
 *    (SUMIF, COUNTIF, AVERAGEIF(S), MAXIFS, MINIFS on equality criteria)
 * Memo groups hold whole function results keyed by (function, criteria) for a list of areas.
 *
 * Everything is invalidated precisely: the engine reports every written / dirtied rectangle and
 * entries (and memo groups) intersecting it are dropped. A per-sheet bounding box of all cached
 * areas makes the common miss (a write nowhere near a cached range) a few comparisons.
 *
 * Positions in criteria indexes are flat `r * cols + c` offsets in the area's own grid, sorted
 * ascending (= the row-major order the linear scan visits).
 */
import type { ErrorValue } from '../model/types'
import type { SumCache } from './sumcache'
import { isErr, lookupEquals, lookupKey, parseNumber, type Area, type Scalar } from './values'

/** Equality criteria an index can answer (candidates are still verified by the predicate). */
export type CritKey = { kind: 'num'; n: number } | { kind: 'text'; s: string } | { kind: 'key'; k: string }

type Reader = (sheetId: string, row: number, col: number) => Scalar

class Entry {
  /** Exact-match index over the first `lkVals.length` cells (see exactFind). */
  lkVals: Scalar[] | null = null
  /** lookup key ('s' + lowercase text, 'b1'/'b0', 'e' + code) -> positions ascending. */
  lkKeys: Map<string, number[]> | null = null
  /** Numbers ascending + their positions (ties by position). */
  lkNumVals: Float64Array | null = null
  lkNumPos: Int32Array | null = null
  /** Snapshot of the first `values.length` cells (vertical or horizontal 1-D areas). */
  values: Scalar[] | null = null
  /** Criteria index: lowercase text -> positions; 'b1'/'b0'/'e#CODE' -> positions. */
  text: Map<string, number[]> | null = null
  keys: Map<string, number[]> | null = null
  /** Sorted numeric index (numbers and numeric text): values ascending + their positions. */
  numVals: Float64Array | null = null
  numPos: Int32Array | null = null
  critRows = 0
  critCols = 0
  /** Row-major snapshot of the first gridRows x gridCols cells (criteria scans). */
  grid: Scalar[] | null = null
  gridRows = 0
  gridCols = 0
  size = 0
  /** Still in the cache (cleared when dropped: the last-entry fast path checks it). */
  alive = true
  constructor(
    readonly key: string,
    readonly sheetId: string,
    readonly r1: number,
    readonly c1: number,
    readonly r2: number,
    readonly c2: number
  ) {}
}

class MemoGroup {
  readonly results = new Map<string, number | ErrorValue | { thrown: ErrorValue }>()
  constructor(readonly areas: Area[]) {}
}

interface Box {
  r1: number
  c1: number
  r2: number
  c2: number
}

const MAX_ENTRIES = 256
const MAX_CELLS = 8_000_000
const MAX_MEMO = 100_000

const areaKey = (a: Area) => `${a.sheetId.length}:${a.sheetId}|${a.r1}|${a.c1}|${a.r2}|${a.c2}`

export class RangeCache {
  private entries = new Map<string, Entry>()
  private memos = new Map<string, MemoGroup>()
  private boxes = new Map<string, Box>()
  private cells = 0
  /** Diagnostics: criteria/lookup index builds. */
  builds = 0

  constructor(private readonly read: Reader) {}

  get size(): number {
    return this.entries.size + this.memos.size + this.sumCount
  }

  /** Incremental SUM caches by sheet (sumcache.ts): they follow band steps instead of clearing. */
  private sums = new Map<string, Set<SumCache>>()
  private sumCount = 0

  addSum(sheetId: string, c: SumCache): void {
    let set = this.sums.get(sheetId)
    if (!set) this.sums.set(sheetId, (set = new Set()))
    if (!set.has(c)) {
      set.add(c)
      this.sumCount++
    }
  }

  removeSum(sheetId: string, c: SumCache): void {
    const set = this.sums.get(sheetId)
    if (set?.delete(c)) {
      this.sumCount--
      if (!set.size) this.sums.delete(sheetId)
    }
  }

  /** A band step on a sheet (the lookup caches are cleared; the SUM caches follow it). */
  sumsStep(sheetId: string, rows: boolean, ids: ArrayLike<number>, more: ArrayLike<number>): void {
    const set = this.sums.get(sheetId)
    if (!set) return
    for (const c of set) {
      c.step(rows, ids)
      if (more.length) c.step(rows, more)
    }
  }

  /** Everything (keepSums: the lookup / criteria caches only, before a band step). */
  clear(keepSums = false): void {
    if (!keepSums) {
      this.sums.clear()
      this.sumCount = 0
    }
    this.last = null
    this.entries.clear()
    this.memos.clear()
    this.boxes.clear()
    this.cells = 0
  }

  /** Drop everything cached for areas intersecting the rectangle. */
  invalidate(sheetId: string, r1: number, c1: number, r2: number, c2: number): void {
    const sums = this.sums.get(sheetId)
    if (sums) for (const c of sums) c.touch(r1, c1, r2, c2)
    const b = this.boxes.get(sheetId)
    if (b === undefined || r2 < b.r1 || r1 > b.r2 || c2 < b.c1 || c1 > b.c2) return
    for (const [k, e] of this.entries) {
      if (e.sheetId === sheetId && !(r2 < e.r1 || r1 > e.r2 || c2 < e.c1 || c1 > e.c2)) {
        this.entries.delete(k)
        e.alive = false
        this.cells -= e.size
      }
    }
    for (const [k, g] of this.memos) {
      for (const a of g.areas) {
        if (a.sheetId === sheetId && !(r2 < a.r1 || r1 > a.r2 || c2 < a.c1 || c1 > a.c2)) {
          this.memos.delete(k)
          break
        }
      }
    }
    if (!this.entries.size && !this.memos.size) this.boxes.clear()
  }

  private cover(a: Area): void {
    const b = this.boxes.get(a.sheetId)
    if (!b) this.boxes.set(a.sheetId, { r1: a.r1, c1: a.c1, r2: a.r2, c2: a.c2 })
    else {
      if (a.r1 < b.r1) b.r1 = a.r1
      if (a.c1 < b.c1) b.c1 = a.c1
      if (a.r2 > b.r2) b.r2 = a.r2
      if (a.c2 > b.c2) b.c2 = a.c2
    }
  }

  /** The entry used last (consecutive lookups into one range skip the key and the LRU refresh). */
  private last: Entry | null = null

  private entry(a: Area): Entry {
    const l = this.last
    if (l !== null && l.alive && l.r1 === a.r1 && l.c1 === a.c1 && l.r2 === a.r2 && l.c2 === a.c2 && l.sheetId === a.sheetId) return l
    const e = this.entryByKey(a)
    this.last = e
    return e
  }

  private entryByKey(a: Area): Entry {
    const k = areaKey(a)
    let e = this.entries.get(k)
    if (e) {
      // LRU refresh
      this.entries.delete(k)
      this.entries.set(k, e)
      return e
    }
    e = new Entry(k, a.sheetId, a.r1, a.c1, a.r2, a.c2)
    this.entries.set(k, e)
    this.cover(a)
    return e
  }

  private grew(e: Entry, n: number): void {
    e.size += n
    this.cells += n
    while ((this.entries.size > MAX_ENTRIES || this.cells > MAX_CELLS) && this.entries.size > 1) {
      const [k, old] = this.entries.entries().next().value!
      if (old === e) break
      this.entries.delete(k)
      old.alive = false
      this.cells -= old.size
    }
  }

  // -------------------------------------------------------------------------
  // Lookups (1-D areas)
  // -------------------------------------------------------------------------

  /**
   * Offset of the first (or last) of the first `len` cells of a 1-D area that lookupEquals
   * `target`, or -1: exactly what a linear scan with lookupEquals finds. Candidates come from the
   * index and are verified with lookupEquals. `target` must not be null (blank targets have their
   * own scan semantics).
   */
  exactFind(a: Area, len: number, target: Scalar, last = false): number {
    const e = this.lookupEntry(a, len)
    const vals = e.lkVals!
    if (typeof target === 'number') {
      if (!e.lkNumVals) buildLookupNumeric(e)
      const nv = e.lkNumVals!
      const np = e.lkNumPos!
      // numEq(v, t) implies |v - t| <= 2|t|·1e-15: a generous window, every candidate verified
      const tol = Math.abs(target) * 4e-15
      const top = target + tol
      let best = -1
      for (let i = lowerBound(nv, target - tol); i < nv.length && nv[i] <= top; i++) {
        const p = np[i]
        if (!lookupEquals(vals[p], target)) continue
        if (best < 0 || (last ? p > best : p < best)) best = p
      }
      return best
    }
    const k = lookupKey(target)
    if (k === null) return -1
    const list = e.lkKeys!.get(k)
    if (!list) return -1
    if (last) {
      for (let i = list.length - 1; i >= 0; i--) if (lookupEquals(vals[list[i]], target)) return list[i]
    } else {
      for (let i = 0; i < list.length; i++) if (lookupEquals(vals[list[i]], target)) return list[i]
    }
    return -1
  }

  private lookupEntry(a: Area, len: number): Entry {
    const e = this.entry(a)
    if (e.lkVals && e.lkVals.length === len) return e
    this.builds++
    const vals: Scalar[] = new Array(len)
    const keys = new Map<string, number[]>()
    const vertical = a.c1 === a.c2
    for (let i = 0; i < len; i++) {
      const v = vertical ? this.read(a.sheetId, a.r1 + i, a.c1) : this.read(a.sheetId, a.r1, a.c1 + i)
      vals[i] = v
      if (v === null || typeof v === 'number') continue
      const k = lookupKey(v)!
      const l = keys.get(k)
      if (l) l.push(i)
      else keys.set(k, [i])
    }
    // the reads may have recalculated cells inside the area (which invalidates): re-register
    const e2 = this.entry(a)
    e2.lkVals = vals
    e2.lkKeys = keys
    e2.lkNumVals = null
    e2.lkNumPos = null
    this.grew(e2, len)
    return e2
  }

  /** The first `len` cells of a 1-D area (vertical when c1 === c2). */
  values(a: Area, len: number): Scalar[] {
    const e = this.entry(a)
    if (e.values && e.values.length === len) return e.values
    this.builds++
    const out: Scalar[] = new Array(len)
    const vertical = a.c1 === a.c2
    for (let i = 0; i < len; i++) out[i] = vertical ? this.read(a.sheetId, a.r1 + i, a.c1) : this.read(a.sheetId, a.r1, a.c1 + i)
    const e2 = this.entry(a)
    e2.values = out
    this.grew(e2, len)
    return out
  }

  /** Row-major snapshot of the first rows x cols cells of an area (top-left anchored). */
  grid(a: Area, rows: number, cols: number): Scalar[] {
    const e = this.entry(a)
    if (e.grid && e.gridRows === rows && e.gridCols === cols) return e.grid
    this.builds++
    const out: Scalar[] = new Array(rows * cols)
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) out[r * cols + c] = this.read(a.sheetId, a.r1 + r, a.c1 + c)
    const e2 = this.entry(a)
    e2.grid = out
    e2.gridRows = rows
    e2.gridCols = cols
    this.grew(e2, rows * cols)
    return out
  }

  // -------------------------------------------------------------------------
  // Criteria
  // -------------------------------------------------------------------------

  /**
   * Positions (flat r * cols + c, ascending) in the area's grid whose value may satisfy an
   * equality criterion, restricted to the scanned rows x cols. A superset of the matches: the
   * caller verifies each with the real predicate.
   */
  candidates(a: Area, rows: number, cols: number, key: CritKey): ArrayLike<number> {
    const e = this.critEntry(a, rows, cols)
    if (key.kind === 'text') return e.text!.get(key.s) ?? EMPTY
    if (key.kind === 'key') return e.keys!.get(key.k) ?? EMPTY
    if (!e.numVals) this.buildNumeric(e, a)
    const vals = e.numVals!
    const pos = e.numPos!
    const n = key.n
    const tol = Math.abs(n) * 1e-14
    const lo = lowerBound(vals, n - tol)
    const hi = upperBound(vals, n + tol)
    if (hi <= lo) return EMPTY
    if (hi - lo === 1) return [pos[lo]]
    const out = Array.from(pos.subarray(lo, hi))
    out.sort((x, y) => x - y)
    return out
  }

  private critEntry(a: Area, rows: number, cols: number): Entry {
    const e = this.entry(a)
    if (e.text && e.critRows === rows && e.critCols === cols) return e
    this.builds++
    const text = new Map<string, number[]>()
    const keys = new Map<string, number[]>()
    const width = a.c2 - a.c1 + 1
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        const v = this.read(a.sheetId, a.r1 + r, a.c1 + c)
        if (v === null || typeof v === 'number') continue
        const p = r * width + c
        if (typeof v === 'string') {
          const k = v.toLowerCase()
          const l = text.get(k)
          if (l) l.push(p)
          else text.set(k, [p])
        } else {
          const k = typeof v === 'boolean' ? (v ? 'b1' : 'b0') : 'e' + v.code
          const l = keys.get(k)
          if (l) l.push(p)
          else keys.set(k, [p])
        }
      }
    }
    const e2 = this.entry(a)
    e2.text = text
    e2.keys = keys
    e2.numVals = null
    e2.numPos = null
    e2.critRows = rows
    e2.critCols = cols
    this.grew(e2, rows * cols)
    return e2
  }

  private buildNumeric(e: Entry, a: Area): void {
    const width = a.c2 - a.c1 + 1
    const vs: number[] = []
    const ps: number[] = []
    for (let r = 0; r < e.critRows; r++) {
      for (let c = 0; c < e.critCols; c++) {
        const v = this.read(a.sheetId, a.r1 + r, a.c1 + c)
        let x: number | null = null
        if (typeof v === 'number') x = v
        else if (typeof v === 'string') x = parseNumber(v)
        if (x === null || Number.isNaN(x)) continue
        vs.push(x)
        ps.push(r * width + c)
      }
    }
    const order = new Int32Array(vs.length)
    for (let i = 0; i < order.length; i++) order[i] = i
    order.sort((i, j) => vs[i] - vs[j] || ps[i] - ps[j])
    const vals = new Float64Array(order.length)
    const pos = new Int32Array(order.length)
    for (let i = 0; i < order.length; i++) {
      vals[i] = vs[order[i]]
      pos[i] = ps[order[i]]
    }
    e.numVals = vals
    e.numPos = pos
  }

  // -------------------------------------------------------------------------
  // Result memo
  // -------------------------------------------------------------------------

  /**
   * A function result that depends only on the contents of `areas` and `key`: computed once
   * until any of the areas changes. Thrown error values are memoised and re-thrown.
   */
  memo(areas: Area[], key: string, compute: () => number | ErrorValue): number | ErrorValue {
    let gk = ''
    for (const a of areas) gk += areaKey(a) + ';'
    let g = this.memos.get(gk)
    if (g) {
      const hit = g.results.get(key)
      if (hit !== undefined) {
        if (typeof hit === 'object' && 'thrown' in hit) throw hit.thrown
        return hit
      }
    }
    let res: number | ErrorValue
    try {
      res = compute()
    } catch (err) {
      if (isErr(err)) this.store(gk, areas, key, { thrown: err })
      throw err
    }
    this.store(gk, areas, key, res)
    return res
  }

  private store(gk: string, areas: Area[], key: string, v: number | ErrorValue | { thrown: ErrorValue }): void {
    // computing may have invalidated (recalculated cells inside the areas): look the group up again
    let g = this.memos.get(gk)
    if (!g) {
      g = new MemoGroup(areas.map((a) => ({ ...a })))
      this.memos.set(gk, g)
      for (const a of areas) this.cover(a)
      if (this.memos.size > MAX_ENTRIES) this.memos.delete(this.memos.keys().next().value!)
    }
    if (g.results.size >= MAX_MEMO) g.results.clear()
    g.results.set(key, v)
  }
}

const EMPTY: number[] = []

function buildLookupNumeric(e: Entry): void {
  const vals = e.lkVals!
  const ps: number[] = []
  for (let i = 0; i < vals.length; i++) if (typeof vals[i] === 'number') ps.push(i)
  ps.sort((x, y) => (vals[x] as number) - (vals[y] as number) || x - y)
  const nv = new Float64Array(ps.length)
  const np = new Int32Array(ps.length)
  for (let i = 0; i < ps.length; i++) {
    np[i] = ps[i]
    nv[i] = vals[ps[i]] as number
  }
  e.lkNumVals = nv
  e.lkNumPos = np
}

function lowerBound(a: Float64Array, x: number): number {
  let lo = 0
  let hi = a.length
  while (lo < hi) {
    const m = (lo + hi) >> 1
    if (a[m] < x) lo = m + 1
    else hi = m
  }
  return lo
}

function upperBound(a: Float64Array, x: number): number {
  let lo = 0
  let hi = a.length
  while (lo < hi) {
    const m = (lo + hi) >> 1
    if (a[m] <= x) lo = m + 1
    else hi = m
  }
  return lo
}
