import { MAX_COLS, type RangeAddress } from '@core/model/address'

/** No point objects or changed-key copies. Probe the smaller of the range and key set. */
export function changedRangeIntersects(keys: ReadonlySet<number>, range: RangeAddress, exclude?: RangeAddress): boolean {
  const { start, end } = range
  if (exclude && exclude.start.row <= start.row && exclude.start.col <= start.col && exclude.end.row >= end.row && exclude.end.col >= end.col) return false
  const outside = (row: number, col: number) => !exclude || row < exclude.start.row || row > exclude.end.row || col < exclude.start.col || col > exclude.end.col
  const area = (end.row - start.row + 1) * (end.col - start.col + 1)
  if (area <= keys.size) {
    for (let row = start.row; row <= end.row; row++) {
      for (let col = start.col; col <= end.col; col++) {
        if (outside(row, col) && keys.has(row * MAX_COLS + col)) return true
      }
    }
  } else {
    for (const key of keys) {
      const row = Math.floor(key / MAX_COLS), col = key % MAX_COLS
      if (row >= start.row && row <= end.row && col >= start.col && col <= end.col && outside(row, col)) return true
    }
  }
  return false
}
