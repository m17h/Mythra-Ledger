/**
 * Pixel geometry along one axis (rows or columns) with sparse custom sizes.
 * Pure TS (no DOM) — unit tested. O(log m) offset lookups where m = number of
 * custom-sized / hidden entries, so it stays fast at 1,048,576 rows.
 */
export class Axis {
  readonly count: number
  readonly defaultSize: number
  /** Sorted indices that have a non-default size. */
  private idx: Int32Array
  /** Size of each overridden index. */
  private sizes: Float64Array
  /** prefix[k] = sum over j<k of (sizes[j] - defaultSize). */
  private prefix: Float64Array

  /** `tail`: everything from this index on has no size. */
  constructor(count: number, defaultSize: number, overrides: Iterable<[number, number]>, private readonly tail = count) {
    this.count = count
    this.defaultSize = defaultSize
    const list = [...overrides].filter(([i, s]) => i >= 0 && i < Math.min(count, tail) && s !== defaultSize).sort((a, b) => a[0] - b[0])
    // dedupe (last wins)
    const dedup: [number, number][] = []
    for (const e of list) {
      if (dedup.length && dedup[dedup.length - 1][0] === e[0]) dedup[dedup.length - 1] = e
      else dedup.push(e)
    }
    this.idx = new Int32Array(dedup.length)
    this.sizes = new Float64Array(dedup.length)
    this.prefix = new Float64Array(dedup.length + 1)
    dedup.forEach(([i, s], k) => {
      this.idx[k] = i
      this.sizes[k] = s
      this.prefix[k + 1] = this.prefix[k] + (s - defaultSize)
    })
  }

  /** Number of override entries with index < i. */
  private lowerBound(i: number): number {
    let lo = 0, hi = this.idx.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.idx[mid] < i) lo = mid + 1
      else hi = mid
    }
    return lo
  }

  size(i: number): number {
    if (i >= this.tail) return 0
    const k = this.lowerBound(i)
    return k < this.idx.length && this.idx[k] === i ? this.sizes[k] : this.defaultSize
  }

  /** Start offset of index i (i may equal count => total). */
  offset(i: number): number {
    if (i <= 0) return 0
    i = Math.min(i, this.count, this.tail)
    return i * this.defaultSize + this.prefix[this.lowerBound(i)]
  }

  get total(): number {
    return this.offset(this.count)
  }

  /** Index whose span contains pixel `px` (clamped to [0, count-1]). Zero-size entries are skipped. */
  indexAt(px: number): number {
    if (px <= 0) return this.firstVisibleFrom(0)
    let lo = 0, hi = this.count - 1
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1
      if (this.offset(mid) <= px) lo = mid
      else hi = mid - 1
    }
    // lo has offset <= px; if it is zero-sized move forward
    return this.firstVisibleFrom(lo)
  }

  isHidden(i: number): boolean {
    return this.size(i) <= 0
  }

  /** First index >= i with positive size (or count-1). */
  firstVisibleFrom(i: number): number {
    return Math.min(this.count - 1, this.nextVisible(i))
  }

  /** Unlike firstVisibleFrom, returns count at EOF; skips huge hidden runs logarithmically. */
  nextVisible(i: number): number {
    const start = Math.max(0, i)
    if (start >= this.count || this.size(start) > 0) return start
    const px = this.offset(start)
    let lo = start, hi = this.count
    while (lo < hi) {
      const mid = (lo + hi) >>> 1
      if (this.offset(mid + 1) <= px) lo = mid + 1
      else hi = mid
    }
    return lo
  }

  /** Value equality for rebuilt axes (e.g. a rename changed layoutVersion, not geometry). */
  equals(other: Axis): boolean {
    if (this === other) return true
    if (this.count !== other.count || this.defaultSize !== other.defaultSize || this.tail !== other.tail || this.idx.length !== other.idx.length) return false
    for (let i = 0; i < this.idx.length; i++) if (this.idx[i] !== other.idx[i] || this.sizes[i] !== other.sizes[i]) return false
    return true
  }

  /** Next visible index after i in direction dir (+1/-1), or i if none. */
  step(i: number, dir: 1 | -1): number {
    let j = i + dir
    while (j >= 0 && j < this.count && this.size(j) <= 0) j += dir
    return j < 0 || j >= this.count ? i : j
  }

  /** Iterate indexes overlapping [fromPx, toPx). */
  range(fromPx: number, toPx: number): { first: number; last: number } {
    const first = this.indexAt(fromPx)
    let last = this.indexAt(Math.max(fromPx, toPx - 0.01))
    if (last < first) last = first
    return { first, last }
  }
}
