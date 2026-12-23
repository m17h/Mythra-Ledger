/** A set of cells kept as row runs per column, for selections that may cover whole sheets. */
import type { RangeAddress } from '../model/address'

type Run = [number, number]

export class CellSet {
  private cols = new Map<number, Run[]>()

  /** Add a block; returns the parts that were not in the set yet. */
  add(r: RangeAddress): RangeAddress[] {
    const fresh: RangeAddress[] = []
    for (let col = r.start.col; col <= r.end.col; col++) {
      for (const [a, b] of this.addRun(col, r.start.row, r.end.row)) {
        const last = fresh[fresh.length - 1]
        if (last && last.end.col === col - 1 && last.start.row === a && last.end.row === b) last.end.col = col
        else fresh.push({ start: { row: a, col }, end: { row: b, col } })
      }
    }
    return fresh
  }

  /** Append or merge the rows a..b of a column. Runs added in ascending order cost O(1). */
  private addRun(col: number, a: number, b: number): Run[] {
    let list = this.cols.get(col)
    if (!list) this.cols.set(col, (list = []))
    const last = list[list.length - 1]
    if (!last || a > last[1] + 1) {
      list.push([a, b])
      return [[a, b]]
    }
    // First run that ends at or after a - 1.
    let lo = 0, hi = list.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (list[mid][1] < a - 1) lo = mid + 1
      else hi = mid
    }
    const fresh: Run[] = []
    let from = a, to = b, at = a, end = lo
    while (end < list.length && list[end][0] <= b + 1) {
      const [x, y] = list[end]
      if (at < x && at <= b) fresh.push([at, Math.min(b, x - 1)])
      at = Math.max(at, y + 1)
      from = Math.min(from, x)
      to = Math.max(to, y)
      end++
    }
    if (at <= b) fresh.push([at, b])
    list.splice(lo, end - lo, [from, to])
    return fresh
  }

  get size(): number {
    let n = 0
    for (const list of this.cols.values()) for (const [a, b] of list) n += b - a + 1
    return n
  }

  /** The set as rectangles, top left first. Stops with null past `limit`. */
  ranges(limit = Infinity): RangeAddress[] | null {
    const out: RangeAddress[] = []
    let open = new Map<string, RangeAddress>()
    let prev = -2
    for (const col of [...this.cols.keys()].sort((a, b) => a - b)) {
      const next = new Map<string, RangeAddress>()
      for (const [a, b] of this.cols.get(col)!) {
        const key = `${a},${b}`
        const left = col === prev + 1 ? open.get(key) : undefined
        if (left) left.end.col = col
        else {
          if (out.length >= limit) return null
          out.push({ start: { row: a, col }, end: { row: b, col } })
        }
        next.set(key, left ?? out[out.length - 1])
      }
      open = next
      prev = col
    }
    return out.sort((x, y) => x.start.row - y.start.row || x.start.col - y.start.col)
  }
}
