/**
 * Exact incremental SUM over a large range (column totals): a band edit or a few changed cells
 * must not rescan 200k rows.
 *
 * SUM is a Kahan sum in row-major order. When every number in the range is a multiple of 2^-F
 * and the sum of their magnitudes times 2^F is at most 2^53, every partial sum is exactly
 * representable: Kahan's compensation stays 0 and the result is the exact sum, in ANY order. Then
 * the total can be kept as exact partial sums per chunk of 4096 row ids (row ids never move, so a
 * band edit only touches the chunks of the inserted / removed ids) and is bit-identical to the
 * full scan. When the condition does not hold (fractions such as 0.1, huge values, an error in
 * the range: SUM returns the first one in row-major order), the caller scans as before.
 *
 * Invalidation: the engine reports every written / dirtied rectangle (RangeCache.invalidate ->
 * touch) and every band step (step); any other order change of the sheet (a sort permutation, a
 * column edit) is caught by the order revisions and drops the cache.
 */
import { MAX_COLS as MAX_COLS_ } from '../model/address'
import type { Sheet } from '../model/sheet'

const MAX_COLS = MAX_COLS_
const CHUNK_BITS = 12
const CHUNK = 1 << CHUNK_BITS
/** Fraction bits tried (multiples of 2^-MAX_FRAC); beyond: not exact-safe. */
const MAX_FRAC = 30
const LIMIT = 2 ** 53

interface Chunk {
  sum: number
  abs: number
  /** Fraction bits needed (0: integers), > MAX_FRAC: not exact-safe. */
  frac: number
  /** An error or a non-exact number in the chunk. */
  bad: boolean
}

/** Fraction bits of v (0 for integers), or MAX_FRAC + 1 when v is not a short dyadic fraction. */
function fracBits(v: number): number {
  if (Number.isInteger(v)) return 0
  if (!isFinite(v)) return MAX_FRAC + 1
  let x = v
  for (let k = 1; k <= MAX_FRAC; k++) {
    x *= 2
    if (Number.isInteger(x)) return k
  }
  return MAX_FRAC + 1
}

export class SumCache {
  private chunks = new Map<number, Chunk>()
  private dirty = new Set<number>()
  private all = true
  private rowsRev: number
  private colsRev: number
  /** Logical bounds at the last use (to filter invalidations). */
  private lr1 = -1
  private lr2 = -1
  private lc1 = -1
  private lc2 = -1
  /** Uses since the cache last had to be rebuilt in full (diagnostics). */
  hits = 0

  constructor(
    readonly sheet: Sheet,
    readonly key: string
  ) {
    this.rowsRev = sheet.rows.revision
    this.colsRev = sheet.cols.revision
  }

  /** Cells in [r1..r2] x [c1..c2] changed (or will be recalculated). */
  touch(r1: number, c1: number, r2: number, c2: number): void {
    if (this.all || c2 < this.lc1 || c1 > this.lc2 || r2 < this.lr1 || r1 > this.lr2) return
    const a = Math.max(r1, this.lr1)
    const b = Math.min(r2, this.lr2)
    if (b - a > 4 * CHUNK) {
      this.all = true
      return
    }
    const rows = this.sheet.rows
    for (let r = a; r <= b; r++) this.dirty.add(rows.id(r) >>> CHUNK_BITS)
  }

  /** A band step of the sheet: the chunks of the lines that came or went change. */
  step(rowsAxis: boolean, ids: ArrayLike<number>): void {
    if (!rowsAxis) this.all = true
    else for (let i = 0; i < ids.length; i++) this.dirty.add(ids[i] >>> CHUNK_BITS)
    this.rowsRev = this.sheet.rows.revision
    this.colsRev = this.sheet.cols.revision
  }

  /**
   * The exact sum of the numbers in [r1..r2] x [c1..c2] (every cell already calculated), or null
   * when the range is not exact-safe (the caller scans).
   */
  total(r1: number, c1: number, r2: number, c2: number): number | null {
    const sheet = this.sheet
    if (sheet.rows.revision !== this.rowsRev || sheet.cols.revision !== this.colsRev || c1 !== this.lc1 || c2 !== this.lc2) {
      this.all = true
      this.rowsRev = sheet.rows.revision
      this.colsRev = sheet.cols.revision
    }
    // a range that grew / shrank at its ends: the chunks of the rows in between
    if (!this.all && (r1 !== this.lr1 || r2 !== this.lr2)) {
      const rows = sheet.rows
      const mark = (a: number, b: number) => {
        if (b - a > 4 * CHUNK) this.all = true
        else for (let r = a; r <= b && !this.all; r++) this.dirty.add(rows.id(r) >>> CHUNK_BITS)
      }
      if (r1 < this.lr1) mark(r1, this.lr1 - 1)
      if (r1 > this.lr1) mark(this.lr1, r1 - 1)
      if (r2 > this.lr2) mark(this.lr2 + 1, r2)
      if (r2 < this.lr2) mark(r2 + 1, this.lr2)
    }
    this.lr1 = r1
    this.lr2 = r2
    this.lc1 = c1
    this.lc2 = c2
    if (this.all) {
      // (an error or an inexact number: unusable until something changes; the caller scans)
      if (!this.rebuildAll(r1, c1, r2, c2)) return null
    } else {
      for (const k of this.dirty) this.rebuildChunk(k, r1, c1, r2, c2)
      this.hits++
    }
    this.dirty.clear()
    let sum = 0
    let abs = 0
    let frac = 0
    for (const ch of this.chunks.values()) {
      if (ch.bad) return null
      if (ch.frac > frac) frac = ch.frac
      abs += ch.abs
      sum += ch.sum
    }
    if (frac > MAX_FRAC || abs * 2 ** frac > LIMIT) return null
    return sum
  }

  /** Every chunk afresh; false (and still all dirty) at the first value that is not exact-safe. */
  private rebuildAll(r1: number, c1: number, r2: number, c2: number): boolean {
    this.chunks.clear()
    const rows = this.sheet.rows
    const cells = this.sheet.cells
    for (let r = r1; r <= r2; r++) {
      const k = rows.id(r) >>> CHUNK_BITS
      let ch = this.chunks.get(k)
      if (!ch) this.chunks.set(k, (ch = { sum: 0, abs: 0, frac: 0, bad: false }))
      for (let c = c1; c <= c2; c++) add(ch, cells.valueAt(r, c))
      if (ch.bad) {
        this.chunks.clear()
        return false
      }
    }
    this.all = false
    return true
  }

  private rebuildChunk(k: number, r1: number, c1: number, r2: number, c2: number): void {
    const rows = this.sheet.rows
    const cells = this.sheet.cells
    const ch: Chunk = { sum: 0, abs: 0, frac: 0, bad: false }
    let any = false
    const base = k << CHUNK_BITS
    const lim = Math.min(base + CHUNK, rows.idLimit)
    for (let id = base; id < lim; id++) {
      const r = rows.pos(id)
      if (r < r1 || r > r2) continue
      any = true
      for (let c = c1; c <= c2; c++) add(ch, cells.valueAt(r, c))
    }
    if (any) this.chunks.set(k, ch)
    else this.chunks.delete(k)
  }
}

function add(ch: Chunk, v: unknown): void {
  if (typeof v === 'number') {
    const f = fracBits(v)
    if (f > ch.frac) ch.frac = f
    ch.abs += Math.abs(v)
    ch.sum += v
    if (f > MAX_FRAC) ch.bad = true
  } else if (v !== null && typeof v === 'object') ch.bad = true // an error: the first one wins (scan)
}

/** Cache key of a range of a node: column ids and the first row id. */
export const sumKey = (cid1: number, cid2: number, rid1: number): string => cid1 + ',' + cid2 + ',' + rid1

void MAX_COLS
