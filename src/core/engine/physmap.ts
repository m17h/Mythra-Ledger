/**
 * PhysMap: a Map keyed by physKey(rowId, colId) (structure.ts), stored as column id -> row id.
 *
 * physKeys are beyond the small-integer range for almost every row (rowId * 2^22), so a plain
 * `Map<number, V>` boxes and hashes a double on every lookup (~200 ns on an 800k-entry map: the
 * per-node cost of every recalculation). Here a column starts as a small Map on row ids (small
 * integers) and turns into chunked arrays indexed by row id once it is large and dense, so the
 * hot lookups (`getRC`) are two array reads.
 *
 * Same API as the Map it replaces (get / set / has / delete / size / clear / iteration). Iteration
 * order is by column (first-insertion order of columns), then by row id; callers never depended on
 * Map insertion order (ids are not logical order after structural edits anyway).
 */
import { PHYS_COLS as PHYS_COLS_ } from './structure'

// Hot imports rebound to module-local bindings: under vitest's SSR transform every imported
// binding is a module-namespace getter per access (bench and test timings), bundled builds are
// unaffected.
const PHYS_COLS = PHYS_COLS_

const CHUNK_BITS = 12
const CHUNK = 1 << CHUNK_BITS
const MASK = CHUNK - 1
/** A column switches to chunks above this many entries, when dense enough. */
const DENSE_MIN = 2048

class Col<V> {
  map: Map<number, V> | null = new Map()
  chunks: ((V | undefined)[] | undefined)[] | null = null
  n = 0
  min = Infinity
  max = -1
}

export class PhysMap<V> {
  private cols = new Map<number, Col<V>>()
  private count = 0
  /** Last column touched (most lookups stay in one column). */
  private lastCid = -1
  private lastCol: Col<V> | undefined = undefined

  get size(): number {
    return this.count
  }

  private col(cid: number): Col<V> | undefined {
    if (cid === this.lastCid) return this.lastCol
    const c = this.cols.get(cid)
    this.lastCid = cid
    this.lastCol = c
    return c
  }

  getRC(rid: number, cid: number): V | undefined {
    const c = cid === this.lastCid ? this.lastCol : this.col(cid)
    if (c === undefined) return undefined
    if (c.chunks !== null) {
      const ch = c.chunks[rid >>> CHUNK_BITS]
      return ch === undefined ? undefined : ch[rid & MASK]
    }
    return c.map!.get(rid)
  }

  get(pk: number): V | undefined {
    const rid = Math.floor(pk / PHYS_COLS)
    return this.getRC(rid, pk - rid * PHYS_COLS)
  }

  has(pk: number): boolean {
    return this.get(pk) !== undefined
  }

  setRC(rid: number, cid: number, v: V): this {
    let c = this.col(cid)
    if (c === undefined) {
      c = new Col<V>()
      this.cols.set(cid, c)
      this.lastCid = cid
      this.lastCol = c
    }
    if (c.chunks !== null) {
      const k = rid >>> CHUNK_BITS
      let ch = c.chunks[k]
      if (ch === undefined) ch = c.chunks[k] = new Array<V | undefined>(CHUNK).fill(undefined)
      if (ch[rid & MASK] === undefined) {
        c.n++
        this.count++
      }
      ch[rid & MASK] = v
      return this
    }
    const m = c.map!
    const had = m.has(rid)
    m.set(rid, v)
    if (!had) {
      c.n++
      this.count++
      if (rid < c.min) c.min = rid
      if (rid > c.max) c.max = rid
      if (c.n > DENSE_MIN && c.max - c.min + 1 <= c.n * 4) this.densify(c)
    }
    return this
  }

  set(pk: number, v: V): this {
    const rid = Math.floor(pk / PHYS_COLS)
    return this.setRC(rid, pk - rid * PHYS_COLS, v)
  }

  private densify(c: Col<V>): void {
    const chunks: ((V | undefined)[] | undefined)[] = []
    for (const [rid, v] of c.map!) {
      const k = rid >>> CHUNK_BITS
      let ch = chunks[k]
      if (ch === undefined) ch = chunks[k] = new Array<V | undefined>(CHUNK).fill(undefined)
      ch[rid & MASK] = v
    }
    c.chunks = chunks
    c.map = null
  }

  deleteRC(rid: number, cid: number): boolean {
    const c = this.col(cid)
    if (c === undefined) return false
    if (c.chunks !== null) {
      const ch = c.chunks[rid >>> CHUNK_BITS]
      if (ch === undefined || ch[rid & MASK] === undefined) return false
      ch[rid & MASK] = undefined
    } else if (!c.map!.delete(rid)) return false
    c.n--
    this.count--
    if (c.n === 0) {
      this.cols.delete(cid)
      if (this.lastCid === cid) this.lastCol = undefined
    }
    return true
  }

  delete(pk: number): boolean {
    const rid = Math.floor(pk / PHYS_COLS)
    return this.deleteRC(rid, pk - rid * PHYS_COLS)
  }

  clear(): void {
    this.cols.clear()
    this.count = 0
    this.lastCid = -1
    this.lastCol = undefined
  }

  *entries(): IterableIterator<[number, V]> {
    for (const [cid, c] of this.cols) {
      if (c.chunks !== null) {
        const chunks = c.chunks
        for (let k = 0; k < chunks.length; k++) {
          const ch = chunks[k]
          if (ch === undefined) continue
          const base = k << CHUNK_BITS
          for (let i = 0; i < CHUNK; i++) {
            const v = ch[i]
            if (v !== undefined) yield [(base + i) * PHYS_COLS + cid, v]
          }
        }
      } else for (const [rid, v] of c.map!) yield [rid * PHYS_COLS + cid, v]
    }
  }

  *values(): IterableIterator<V> {
    for (const e of this.entries()) yield e[1]
  }

  *keys(): IterableIterator<number> {
    for (const e of this.entries()) yield e[0]
  }

  [Symbol.iterator](): IterableIterator<[number, V]> {
    return this.entries()
  }

  forEach(fn: (v: V, k: number) => void): void {
    for (const [k, v] of this.entries()) fn(v, k)
  }
}
