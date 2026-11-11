/**
 * Status-bar statistics (Sum / Count / Average / Min / Max) for the selection.
 *
 * Big selections on big sheets (Ctrl+A, whole columns, dragging across 100k rows) used to block
 * the UI for most of a second on every pointer move and every edit. Here the work is clipped to
 * the used range, done without per-cell allocations, and — above a budget — time-sliced across
 * frames so selection and typing stay responsive while the numbers catch up.
 */
import { useEffect, useMemo, useState } from 'react'
import { MAX_COLS, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'

export interface SelectionStats {
  sum: number
  count: number
  numCount: number
  min: number
  max: number
}

const EMPTY: SelectionStats = { sum: 0, count: 0, numCount: 0, min: Infinity, max: -Infinity }

/** Cell visits done synchronously; larger selections are computed in slices. */
export const SYNC_BUDGET = 150_000
const SLICE_MS = 10

interface Job {
  stats: SelectionStats
  /** Returns true when finished. Processes at most `budget` cells per call. */
  step(budget: number): boolean
}

function clip(r: RangeAddress, used: RangeAddress): RangeAddress | null {
  const c = {
    start: { row: Math.max(r.start.row, used.start.row), col: Math.max(r.start.col, used.start.col) },
    end: { row: Math.min(r.end.row, used.end.row), col: Math.min(r.end.col, used.end.col) }
  }
  return c.start.row <= c.end.row && c.start.col <= c.end.col ? c : null
}

/** Estimated cell visits for a selection (used to decide sync vs sliced). */
export function statsCost(sheet: Sheet, ranges: RangeAddress[]): number {
  const used = sheet.usedRange()
  if (!used) return 0
  let n = 0
  for (const r of ranges) {
    const c = clip(r, used)
    if (c) n += Math.min((c.end.row - c.start.row + 1) * (c.end.col - c.start.col + 1), sheet.cells.size)
  }
  return n
}

export function statsJob(sheet: Sheet, ranges: RangeAddress[]): Job {
  const stats: SelectionStats = { ...EMPTY }
  const used = sheet.usedRange()
  const parts = used ? ranges.map((r) => clip(r, used)).filter((r): r is RangeAddress => !!r) : []
  const seen = parts.length > 1 ? new Set<number>() : null
  const hiddenR = sheet.hiddenRows
  const hiddenC = sheet.hiddenCols
  const visit = (key: number, row: number, col: number, v: unknown) => {
    if (seen) {
      if (seen.has(key)) return
      seen.add(key)
    }
    if ((hiddenR.size && hiddenR.has(row)) || (hiddenC.size && hiddenC.has(col))) return
    if (v === null || v === '' || v === undefined) return
    stats.count++
    if (typeof v === 'number') {
      stats.numCount++
      stats.sum += v
      if (v < stats.min) stats.min = v
      if (v > stats.max) stats.max = v
    }
  }
  let part = 0
  let row = parts[0]?.start.row ?? 0
  let scan: IterableIterator<[number, { value: unknown }]> | null = null
  return {
    stats,
    step(budget: number): boolean {
      let done = 0
      while (part < parts.length) {
        const r = parts[part]
        const area = (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1)
        if (area > sheet.cells.size) {
          // Sparse relative to the area: test every stored cell for containment.
          if (!scan) scan = sheet.cells.entries()
          for (;;) {
            if (done >= budget) return false
            const it = scan.next()
            if (it.done) break
            done++
            const [key, cell] = it.value
            const rr = Math.floor(key / MAX_COLS)
            const cc = key - rr * MAX_COLS
            if (rr >= r.start.row && rr <= r.end.row && cc >= r.start.col && cc <= r.end.col) visit(key, rr, cc, cell.value)
          }
          scan = null
        } else {
          const width = r.end.col - r.start.col + 1
          for (; row <= r.end.row; row++) {
            if (done >= budget) return false
            const base = row * MAX_COLS
            for (let col = r.start.col; col <= r.end.col; col++) {
              const cell = sheet.cells.get(base + col)
              if (cell) visit(base + col, row, col, cell.value)
            }
            done += width
          }
        }
        part++
        row = parts[part]?.start.row ?? 0
      }
      return true
    }
  }
}

/** Synchronous stats (tests and small selections). */
export function selectionStats(sheet: Sheet, ranges: RangeAddress[]): SelectionStats {
  const job = statsJob(sheet, ranges)
  job.step(Infinity)
  return job.stats
}

/**
 * React hook: exact stats, synchronously when cheap; otherwise computed in ~10ms slices after the
 * selection settles. `pending` is true while a sliced computation is running.
 */
export function useSelectionStats(sheet: Sheet, ranges: RangeAddress[], version: number): SelectionStats & { pending: boolean } {
  const cost = useMemo(() => statsCost(sheet, ranges), [sheet, ranges, version])
  const sync = useMemo(() => (cost <= SYNC_BUDGET ? selectionStats(sheet, ranges) : null), [sheet, ranges, version, cost])
  const [async, setAsync] = useState<{ key: unknown; stats: SelectionStats } | null>(null)
  useEffect(() => {
    if (sync) return
    const job = statsJob(sheet, ranges)
    let timer = 0
    const run = () => {
      const t0 = performance.now()
      let done = false
      while (!done && performance.now() - t0 < SLICE_MS) done = job.step(20_000)
      if (done) setAsync({ key: ranges, stats: { ...job.stats } })
      else timer = window.setTimeout(run, 0)
    }
    // Debounce: dragging a selection produces a new range on every pointer move.
    timer = window.setTimeout(run, 60)
    return () => window.clearTimeout(timer)
  }, [sync, sheet, ranges, version])
  if (sync) return { ...sync, pending: false }
  if (async && async.key === ranges) return { ...async.stats, pending: false }
  return { ...EMPTY, pending: true }
}

