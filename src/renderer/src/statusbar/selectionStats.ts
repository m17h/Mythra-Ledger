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
import { ViewSheet } from '../host/viewWorkbook'
import { hostClient } from '../host/current'

export interface SelectionStats {
  sum: number
  count: number
  numCount: number
  min: number
  max: number
}

const EMPTY: SelectionStats = { sum: 0, count: 0, numCount: 0, min: Infinity, max: -Infinity }

/** Cell visits done synchronously; larger selections are computed in slices. */
export const SYNC_BUDGET = 512
export const SLICE_MS = 0.75

interface Job {
  stats: SelectionStats
  /** Returns true when finished. Processes at most `budget` cells per call. */
  step(budget: number, deadline?: number): boolean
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
    if (((hiddenR.size || sheet.props.hiddenFrom !== undefined) && hiddenR.has(row)) || (hiddenC.size && hiddenC.has(col))) return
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
  let col = parts[0]?.start.col ?? 0
  let scan: IterableIterator<[number, { value: unknown }]> | null = null
  return {
    stats,
    step(budget: number, deadline = Infinity): boolean {
      let done = 0
      while (part < parts.length) {
        const r = parts[part]
        const area = (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1)
        if (area > sheet.cells.size) {
          // Sparse relative to the area: test every stored cell for containment.
          if (!scan) scan = sheet.cells.entries()
          for (;;) {
            if (done >= budget || ((done & 15) === 0 && performance.now() >= deadline)) return false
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
          for (; row <= r.end.row; row++) {
            const base = row * MAX_COLS
            for (; col <= r.end.col; col++) {
              // Check INSIDE the row loop, so a wide row cannot overrun a slice.
              if (done >= budget || ((done & 15) === 0 && performance.now() >= deadline)) return false
              visit(base + col, row, col, sheet.getValue(row, col))
              done++
            }
            col = r.start.col
          }
        }
        part++
        row = parts[part]?.start.row ?? 0
        col = parts[part]?.start.col ?? 0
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

/** Post background slices without timer clamping; cancel abandoned revisions/selections. */
function scheduleSlice(run: () => void): () => void {
  const scheduler = (globalThis as typeof globalThis & {
    scheduler?: { postTask(fn: () => void, opts: { priority: 'background'; signal: AbortSignal }): Promise<void> }
  }).scheduler
  if (scheduler?.postTask) {
    const controller = new AbortController()
    void scheduler.postTask(run, { priority: 'background', signal: controller.signal }).catch((e: unknown) => {
      if (!controller.signal.aborted) console.error('Selection statistics failed', e)
    })
    return () => controller.abort()
  }
  const timer = setTimeout(run, 0)
  return () => clearTimeout(timer)
}

/** Results belong to a sheet + revision + selection, never just the ranges object. */
export function useSelectionStats(sheet: Sheet, ranges: RangeAddress[], version: number): SelectionStats & { pending: boolean } {
  // DocumentHost: the replica holds only visible tiles, so the host computes the statistics.
  const host = sheet instanceof ViewSheet ? hostClient() : null
  const revision = host ? host.revision : version
  const key = useMemo(() => ({ sheet, ranges, version: revision }), [sheet, ranges, revision])
  const [hosted, setHosted] = useState<{ key: typeof key; stats: SelectionStats } | null>(null)
  useEffect(() => {
    if (!host) return
    let cancelled = false
    const timer = setTimeout(() => {
      void host.query<SelectionStats>('stats', ranges, { sheetId: sheet.id, selection: { active: ranges[ranges.length - 1]?.start ?? { row: 0, col: 0 }, ranges } })
        .then((stats) => { if (!cancelled) setHosted({ key, stats }) }, () => {})
    }, 30)
    return () => { cancelled = true; clearTimeout(timer) }
  }, [host, key])
  const local = useLocalSelectionStats(host ? null : sheet, ranges, version)
  if (!host) return local
  if (hosted?.key === key) return { ...hosted.stats, pending: false }
  return { ...EMPTY, pending: true }
}

function useLocalSelectionStats(sheet: Sheet | null, ranges: RangeAddress[], version: number): SelectionStats & { pending: boolean } {
  const key = useMemo(() => ({ sheet, ranges, version }), [sheet, ranges, version])
  const cost = useMemo(() => (sheet ? statsCost(sheet, ranges) : 0), [key])
  const sync = useMemo(() => (!sheet ? EMPTY : cost <= SYNC_BUDGET ? selectionStats(sheet, ranges) : null), [key, cost])
  const [result, setResult] = useState<{ key: typeof key; stats: SelectionStats } | null>(null)
  useEffect(() => {
    if (sync) return
    let cancelled = false
    let cancelSlice = () => {}
    // Debounce dragging, including job construction. Pending is already visible on this render.
    const timer = setTimeout(() => {
      const job = statsJob(sheet!, ranges)
      const run = () => {
        if (cancelled) return
        const done = job.step(Infinity, performance.now() + SLICE_MS)
        if (done) setResult({ key, stats: { ...job.stats } })
        else cancelSlice = scheduleSlice(run)
      }
      cancelSlice = scheduleSlice(run)
    }, 60)
    return () => { cancelled = true; clearTimeout(timer); cancelSlice() }
  }, [sync, key])
  if (sync) return { ...sync, pending: false }
  if (result?.key === key) return { ...result.stats, pending: false }
  return { ...EMPTY, pending: true }
}
