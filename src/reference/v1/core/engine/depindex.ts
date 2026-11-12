/**
 * Reverse dependency index for range references.
 *
 * Every distinct referenced rectangle on a sheet becomes one RangeGroup that
 * holds the set of formulas using it (so 100k copies of `=A1/SUM($A:$A)` share
 * a single group). Small rectangles are registered in a coarse bucket grid;
 * large ones (whole columns, big blocks) live in a short list that is scanned
 * on each query. Queries answer "which groups contain this cell / intersect this rect".
 */

const ROW_SHIFT = 6 // 64 rows per bucket
const COL_SHIFT = 4 // 16 cols per bucket
const COL_BUCKETS = 1024 // 16384 / 16
const MAX_SMALL_BUCKETS = 16

/** Tarjan bookkeeping shared by graph vertices. */
export interface TarjanFields {
  tPass: number
  tIdx: number
  tLow: number
  tOn: boolean
  tSelf: number
}

export class RangeGroup<T> implements TarjanFields {
  readonly deps = new Set<T>()
  tPass = 0
  tIdx = 0
  tLow = 0
  tOn = false
  tSelf = 0
  small = false
  constructor(
    readonly key: string,
    readonly r1: number,
    readonly c1: number,
    readonly r2: number,
    readonly c2: number
  ) {}

  contains(r: number, c: number): boolean {
    return r >= this.r1 && r <= this.r2 && c >= this.c1 && c <= this.c2
  }

  intersects(r1: number, c1: number, r2: number, c2: number): boolean {
    return !(r2 < this.r1 || r1 > this.r2 || c2 < this.c1 || c1 > this.c2)
  }
}

export class RangeIndex<T> {
  private readonly byKey = new Map<string, RangeGroup<T>>()
  private readonly buckets = new Map<number, RangeGroup<T>[]>()
  private readonly large = new Set<RangeGroup<T>>()

  get size(): number {
    return this.byKey.size
  }

  groups(): IterableIterator<RangeGroup<T>> {
    return this.byKey.values()
  }

  add(r1: number, c1: number, r2: number, c2: number, dep: T): RangeGroup<T> {
    const key = `${r1},${c1},${r2},${c2}`
    let g = this.byKey.get(key)
    if (!g) {
      g = new RangeGroup<T>(key, r1, c1, r2, c2)
      this.byKey.set(key, g)
      const rb1 = r1 >> ROW_SHIFT
      const rb2 = r2 >> ROW_SHIFT
      const cb1 = c1 >> COL_SHIFT
      const cb2 = c2 >> COL_SHIFT
      if ((rb2 - rb1 + 1) * (cb2 - cb1 + 1) <= MAX_SMALL_BUCKETS) {
        g.small = true
        for (let rb = rb1; rb <= rb2; rb++) {
          for (let cb = cb1; cb <= cb2; cb++) {
            const bk = rb * COL_BUCKETS + cb
            let list = this.buckets.get(bk)
            if (!list) this.buckets.set(bk, (list = []))
            list.push(g)
          }
        }
      } else this.large.add(g)
    }
    g.deps.add(dep)
    return g
  }

  remove(g: RangeGroup<T>, dep: T): void {
    g.deps.delete(dep)
    if (g.deps.size || this.byKey.get(g.key) !== g) return
    this.byKey.delete(g.key)
    if (!g.small) {
      this.large.delete(g)
      return
    }
    for (let rb = g.r1 >> ROW_SHIFT; rb <= g.r2 >> ROW_SHIFT; rb++) {
      for (let cb = g.c1 >> COL_SHIFT; cb <= g.c2 >> COL_SHIFT; cb++) {
        const bk = rb * COL_BUCKETS + cb
        const list = this.buckets.get(bk)
        if (!list) continue
        const i = list.indexOf(g)
        if (i >= 0) list.splice(i, 1)
        if (!list.length) this.buckets.delete(bk)
      }
    }
  }

  /** Groups containing cell (r, c). */
  queryCell(r: number, c: number, cb: (g: RangeGroup<T>) => void): void {
    const list = this.buckets.get((r >> ROW_SHIFT) * COL_BUCKETS + (c >> COL_SHIFT))
    if (list) for (const g of list) if (g.contains(r, c)) cb(g)
    for (const g of this.large) if (g.contains(r, c)) cb(g)
  }

  /** False when no group can contain cell (r, c) (cheap pre-check, no allocation). */
  mayContain(r: number, c: number): boolean {
    if (this.large.size) return true
    const list = this.buckets.get((r >> ROW_SHIFT) * COL_BUCKETS + (c >> COL_SHIFT))
    if (!list) return false
    for (const g of list) if (g.contains(r, c)) return true
    return false
  }

  /** Push the groups containing cell (r, c) onto `out` (queryCell without a callback). */
  queryCellInto(r: number, c: number, out: unknown[]): void {
    const list = this.buckets.get((r >> ROW_SHIFT) * COL_BUCKETS + (c >> COL_SHIFT))
    if (list) for (const g of list) if (g.contains(r, c)) out.push(g)
    if (this.large.size) for (const g of this.large) if (g.contains(r, c)) out.push(g)
  }

  /** Groups intersecting the rectangle. Each group reported once. */
  queryRect(r1: number, c1: number, r2: number, c2: number, cb: (g: RangeGroup<T>) => void): void {
    const rb1 = r1 >> ROW_SHIFT
    const rb2 = r2 >> ROW_SHIFT
    const cb1 = c1 >> COL_SHIFT
    const cb2 = c2 >> COL_SHIFT
    const span = (rb2 - rb1 + 1) * (cb2 - cb1 + 1)
    if (span > 256) {
      for (const g of this.byKey.values()) if (g.intersects(r1, c1, r2, c2)) cb(g)
      return
    }
    const seen = new Set<RangeGroup<T>>()
    for (let rb = rb1; rb <= rb2; rb++) {
      for (let cbk = cb1; cbk <= cb2; cbk++) {
        const list = this.buckets.get(rb * COL_BUCKETS + cbk)
        if (!list) continue
        for (const g of list) {
          if (!seen.has(g) && g.intersects(r1, c1, r2, c2)) {
            seen.add(g)
            cb(g)
          }
        }
      }
    }
    for (const g of this.large) if (g.intersects(r1, c1, r2, c2)) cb(g)
  }
}
