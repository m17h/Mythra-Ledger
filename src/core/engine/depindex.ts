/**
 * Reverse dependency index for range references.
 *
 * Every distinct referenced rectangle on a sheet becomes one RangeGroup that
 * holds the set of formulas using it (so 100k copies of `=A1/SUM($A:$A)` share
 * a single group). Groups are anchored on permanent row / column ids (whole rows / columns keep
 * fixed numbers), so a structural edit never re-keys them: their logical rectangles are re-derived
 * lazily (an epoch bump) after the sheet's order changed.
 *
 * Small rectangles are registered in a grid of row SEGMENTS × 16-column buckets; large ones (whole
 * columns, big blocks) live in a short list scanned on each query. A segment is a run of lines
 * starting at a given row id and ending before the next segment's first id: lines inserted inside
 * it simply join it and their relative order never changes, so a row insert or delete needs no
 * re-registration (only segments whose first line left the sheet are fixed up).
 */

const SEG_ROWS = 64
const COL_SHIFT = 4 // 16 cols per bucket
const MAX_SMALL_BUCKETS = 16
const ROWS = 1048576

/** Tarjan bookkeeping shared by graph vertices. */
export interface TarjanFields {
  tPass: number
  tIdx: number
  tLow: number
  tOn: boolean
  tSelf: number
}

/** Logical position of a row / column id (-1 when off the sheet). */
export type PosFn = (id: number) => number

/** Shared by an index and its groups: positions, and the epoch rectangles are valid for. */
interface Locator {
  rowPos: PosFn
  colPos: PosFn
  epoch: number
}

interface Seg {
  /** Row id of the segment's first line. */
  first: number
  /** column bucket -> groups */
  map: Map<number, RangeGroup<unknown>[]>
}

export class RangeGroup<T> implements TarjanFields {
  readonly deps = new Set<T>()
  tPass = 0
  tIdx = 0
  tLow = 0
  tOn = false
  tSelf = 0
  /** Segments (and column buckets) it is registered in; null: in the large list or not placed. */
  segs: Seg[] | null = null
  cb1 = 0
  cb2 = 0
  placed = false
  private ep = -1
  private _r1 = -1
  private _c1 = -1
  private _r2 = -1
  private _c2 = -1
  constructor(
    readonly key: string,
    /** Rows are fixed numbers (whole columns), not ids. */
    readonly fixedRows: boolean,
    readonly fixedCols: boolean,
    /** Endpoint ids (or fixed numbers). */
    readonly ra: number,
    readonly ca: number,
    readonly rb: number,
    readonly cb: number,
    private readonly loc: Locator
  ) {}

  /** Re-derive the rectangle when the order changed since it was last computed. */
  sync(): void {
    if (this.ep === this.loc.epoch) return
    this.ep = this.loc.epoch
    const { rowPos, colPos } = this.loc
    const r1 = this.fixedRows ? this.ra : rowPos(this.ra)
    const r2 = this.fixedRows ? this.rb : rowPos(this.rb)
    const c1 = this.fixedCols ? this.ca : colPos(this.ca)
    const c2 = this.fixedCols ? this.cb : colPos(this.cb)
    if (r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0 || r2 < r1 || c2 < c1) {
      this._r1 = this._c1 = this._r2 = this._c2 = -1
      return
    }
    this._r1 = r1
    this._c1 = c1
    this._r2 = r2
    this._c2 = c2
  }

  /** Current logical rectangle (r1 = -1: an endpoint is off the sheet; contains nothing). */
  get r1(): number {
    this.sync()
    return this._r1
  }
  get c1(): number {
    this.sync()
    return this._c1
  }
  get r2(): number {
    this.sync()
    return this._r2
  }
  get c2(): number {
    this.sync()
    return this._c2
  }

  contains(r: number, c: number): boolean {
    this.sync()
    return r >= this._r1 && r <= this._r2 && c >= this._c1 && c <= this._c2
  }

  intersects(r1: number, c1: number, r2: number, c2: number): boolean {
    this.sync()
    return this._r1 >= 0 && !(r2 < this._r1 || r1 > this._r2 || c2 < this._c1 || c1 > this._c2)
  }
}

export class RangeIndex<T> {
  private readonly byKey = new Map<string, RangeGroup<T>>()
  private segs: Seg[] | null = null
  private large = new Set<RangeGroup<T>>()
  /** Groups whose row (column) endpoints are ids, by endpoint id. */
  private readonly byRowEnd = new Map<number, Set<RangeGroup<T>> | RangeGroup<T>>()
  private readonly byColEnd = new Map<number, Set<RangeGroup<T>> | RangeGroup<T>>()
  private readonly loc: Locator

  constructor(
    rowPos: PosFn,
    colPos: PosFn,
    /** Row id at a logical row. */
    private readonly rowId: (row: number) => number
  ) {
    this.loc = { rowPos, colPos, epoch: 0 }
  }

  get size(): number {
    return this.byKey.size
  }

  groups(): IterableIterator<RangeGroup<T>> {
    return this.byKey.values()
  }

  /** Register `dep` on the rectangle with these endpoints (ids unless fixed). */
  add(fixedRows: boolean, fixedCols: boolean, ra: number, ca: number, rb: number, cb: number, dep: T): RangeGroup<T> {
    const key = `${fixedRows ? 'R' : ''}${ra},${rb}|${fixedCols ? 'C' : ''}${ca},${cb}`
    let g = this.byKey.get(key)
    if (!g) {
      g = new RangeGroup<T>(key, fixedRows, fixedCols, ra, ca, rb, cb, this.loc)
      this.byKey.set(key, g)
      if (!fixedRows) {
        addEnd(this.byRowEnd, ra, g)
        if (rb !== ra) addEnd(this.byRowEnd, rb, g)
      }
      if (!fixedCols) {
        addEnd(this.byColEnd, ca, g)
        if (cb !== ca) addEnd(this.byColEnd, cb, g)
      }
      this.place(g)
    }
    g.deps.add(dep)
    return g
  }

  /** Add an existing group's spec again (e.g. for a node brought back by undo). */
  readd(g: RangeGroup<T>, dep: T): RangeGroup<T> {
    return this.add(g.fixedRows, g.fixedCols, g.ra, g.ca, g.rb, g.cb, dep)
  }

  /**
   * Segments covering logical rows up to r: the last segment (open-ended) never holds a group, so
   * new segments are only ever appended after every registered row.
   */
  private ensureSegs(r: number): Seg[] {
    const segs = (this.segs ??= [{ first: this.rowId(0), map: new Map() }])
    const pos = this.loc.rowPos
    for (let start = pos(segs[segs.length - 1].first); start <= r && start + SEG_ROWS < ROWS; start += SEG_ROWS) {
      segs.push({ first: this.rowId(start + SEG_ROWS), map: new Map() })
    }
    return segs
  }

  /** Index of the segment holding logical row r. */
  private segIndex(r: number): number {
    const segs = this.segs!
    const pos = this.loc.rowPos
    let lo = 0
    let hi = segs.length - 1
    while (lo < hi) {
      const m = (lo + hi + 1) >> 1
      if (pos(segs[m].first) <= r) lo = m
      else hi = m - 1
    }
    return lo
  }

  private place(g: RangeGroup<T>): void {
    g.placed = true
    g.segs = null
    if (g.r1 < 0) return
    const cb1 = g.c1 >> COL_SHIFT
    const cb2 = g.c2 >> COL_SHIFT
    if (!g.fixedRows && cb2 - cb1 + 1 <= MAX_SMALL_BUCKETS) {
      const segs = this.ensureSegs(g.r2 + 1)
      const s1 = this.segIndex(g.r1)
      const s2 = this.segIndex(g.r2)
      if ((s2 - s1 + 1) * (cb2 - cb1 + 1) <= MAX_SMALL_BUCKETS) {
        const mine: Seg[] = []
        for (let s = s1; s <= s2; s++) {
          const seg = segs[s]
          mine.push(seg)
          for (let cb = cb1; cb <= cb2; cb++) {
            let list = seg.map.get(cb)
            if (!list) seg.map.set(cb, (list = []))
            list.push(g as RangeGroup<unknown>)
          }
        }
        g.segs = mine
        g.cb1 = cb1
        g.cb2 = cb2
        return
      }
    }
    this.large.add(g)
  }

  private unplace(g: RangeGroup<T>): void {
    if (!g.placed) return
    g.placed = false
    if (!g.segs) {
      this.large.delete(g)
      return
    }
    for (const seg of g.segs) {
      for (let cb = g.cb1; cb <= g.cb2; cb++) {
        const list = seg.map.get(cb)
        if (!list) continue
        const i = list.indexOf(g as RangeGroup<unknown>)
        if (i >= 0) list.splice(i, 1)
        if (!list.length) seg.map.delete(cb)
      }
    }
    g.segs = null
  }

  remove(g: RangeGroup<T>, dep: T): void {
    g.deps.delete(dep)
    if (g.deps.size || this.byKey.get(g.key) !== g) return
    this.byKey.delete(g.key)
    if (!g.fixedRows) {
      delEnd(this.byRowEnd, g.ra, g)
      delEnd(this.byRowEnd, g.rb, g)
    }
    if (!g.fixedCols) {
      delEnd(this.byColEnd, g.ca, g)
      delEnd(this.byColEnd, g.cb, g)
    }
    this.unplace(g)
  }

  /**
   * The sheet's row order changed (an insert or delete at `at`): rectangles are re-derived lazily;
   * segments whose first line left the sheet are fixed up and the groups in emptied segments placed
   * again. O(segments), no per-group work.
   */
  rowsMoved(insert: boolean, at: number): void {
    this.loc.epoch++
    const segs = this.segs
    if (!segs) return
    const pos = this.loc.rowPos
    const dropped: Seg[] = []
    const keep: Seg[] = []
    for (let i = 0; i < segs.length; i++) {
      const s = segs[i]
      if (pos(s.first) >= 0) {
        keep.push(s)
        continue
      }
      // a deleted first line: the line now at `at` starts the segment if it is still inside it
      const next = i + 1 < segs.length ? pos(segs[i + 1].first) : ROWS
      const lastDead = i + 1 >= segs.length || pos(segs[i + 1].first) >= 0
      if (!insert && lastDead && at < next && at < ROWS) {
        s.first = this.rowId(at)
        keep.push(s)
      } else dropped.push(s)
    }
    if (keep.length && pos(keep[0].first) > 0) keep.unshift({ first: this.rowId(0), map: new Map() })
    if (!keep.length) keep.push({ first: this.rowId(0), map: new Map() })
    this.segs = keep
    if (dropped.length) {
      const again = new Set<RangeGroup<T>>()
      for (const s of dropped) for (const list of s.map.values()) for (const g of list) again.add(g as RangeGroup<T>)
      for (const g of again) {
        this.unplace(g)
        this.place(g)
      }
    }
  }

  /** Re-place every group (after the column order changed). */
  refresh(): void {
    this.loc.epoch++
    for (const s of this.segs ?? []) s.map.clear()
    this.large = new Set()
    for (const g of this.byKey.values()) {
      g.placed = false
      g.segs = null
    }
    for (const g of this.byKey.values()) this.place(g)
  }

  /** Groups with a row (rows = true) or column endpoint on one of `ids`. */
  withEndpoint(rows: boolean, ids: ArrayLike<number>, cb: (g: RangeGroup<T>) => void): void {
    const m = rows ? this.byRowEnd : this.byColEnd
    if (!m.size) return
    for (let i = 0; i < ids.length; i++) {
      const e = m.get(ids[i])
      if (e instanceof RangeGroup) cb(e)
      else e?.forEach(cb)
    }
  }

  private bucket(r: number, c: number): RangeGroup<unknown>[] | undefined {
    const segs = this.segs
    if (!segs) return undefined
    return segs[this.segIndex(r)].map.get(c >> COL_SHIFT)
  }

  /** Groups containing cell (r, c). */
  queryCell(r: number, c: number, cb: (g: RangeGroup<T>) => void): void {
    const list = this.bucket(r, c)
    if (list) for (const g of list) if (g.contains(r, c)) cb(g as RangeGroup<T>)
    for (const g of this.large) if (g.contains(r, c)) cb(g)
  }

  /** False when no group can contain cell (r, c) (cheap pre-check, no allocation). */
  mayContain(r: number, c: number): boolean {
    if (this.large.size) return true
    const list = this.bucket(r, c)
    if (!list) return false
    for (const g of list) if (g.contains(r, c)) return true
    return false
  }

  /** Push the groups containing cell (r, c) onto `out` (queryCell without a callback). */
  queryCellInto(r: number, c: number, out: unknown[]): void {
    const list = this.bucket(r, c)
    if (list) for (const g of list) if (g.contains(r, c)) out.push(g)
    if (this.large.size) for (const g of this.large) if (g.contains(r, c)) out.push(g)
  }

  /** Groups intersecting the rectangle. Each group reported once. */
  queryRect(r1: number, c1: number, r2: number, c2: number, cb: (g: RangeGroup<T>) => void): void {
    const segs = this.segs
    const cb1 = c1 >> COL_SHIFT
    const cb2 = c2 >> COL_SHIFT
    if (segs) {
      const s1 = this.segIndex(r1)
      const s2 = this.segIndex(r2)
      if (s2 - s1 + 1 > 256) {
        for (const g of this.byKey.values()) if (g.intersects(r1, c1, r2, c2)) cb(g)
        return
      }
      const seen = new Set<RangeGroup<unknown>>()
      const wide = cb2 - cb1 + 1 > 64
      for (let s = s1; s <= s2; s++) {
        const map = segs[s].map
        if (!map.size) continue
        // a wide rectangle walks the segment's buckets instead of every column bucket
        const lists = wide ? [...map].filter(([k]) => k >= cb1 && k <= cb2).map((e) => e[1]) : null
        for (let cbk = wide ? 0 : cb1; wide ? cbk < lists!.length : cbk <= cb2; cbk++) {
          const list = wide ? lists![cbk] : map.get(cbk)
          if (!list) continue
          for (const g of list) {
            if (!seen.has(g) && g.intersects(r1, c1, r2, c2)) {
              seen.add(g)
              cb(g as RangeGroup<T>)
            }
          }
        }
      }
    }
    for (const g of this.large) if (g.intersects(r1, c1, r2, c2)) cb(g)
  }
}

function addEnd<T>(m: Map<number, Set<RangeGroup<T>> | RangeGroup<T>>, id: number, g: RangeGroup<T>): void {
  const e = m.get(id)
  if (e === undefined) m.set(id, g)
  else if (e instanceof RangeGroup) {
    if (e !== g) m.set(id, new Set([e, g]))
  } else e.add(g)
}

function delEnd<T>(m: Map<number, Set<RangeGroup<T>> | RangeGroup<T>>, id: number, g: RangeGroup<T>): void {
  const e = m.get(id)
  if (e === undefined) return
  if (e instanceof RangeGroup) {
    if (e === g) m.delete(id)
    return
  }
  e.delete(g)
  if (!e.size) m.delete(id)
}
