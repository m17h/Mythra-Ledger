/**
 * Result validation for the perf suite. Everything here runs OUTSIDE the timed regions.
 *
 *  - checkRelations: every data row of the scenario sheet satisfies its formulas, computed from the
 *    row's own values (perf: Q = A+B, R = 2Q, S = A+B+C+D, T = running total of Q over the non-blank
 *    rows; mixed: Q = SUM(A:P), R = running total, S = the lookup table's value, T = SUMIF over the
 *    lookup table, and the column-totals row). Blank rows (an inserted row) are skipped; an
 *    optional extra check covers op-specific columns (fill down U = A*3). Any error value fails.
 *  - fingerprint / sameFingerprint: an exact image of all values in the used columns, to prove that
 *    undo restores the state before the op and redo the state after it.
 */
import type { Workbook } from '../../src/core/model/workbook'
import { LOOKUP_ROWS, type Built, type ScenarioName } from './scenarios'

type V = unknown
const isNum = (v: V): v is number => typeof v === 'number'
const close = (a: number, b: number) => Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b))
const blank = (v: V) => v === null || v === undefined || v === ''

/** Value grid reader for the scenario's data sheet (A:T plus the extra columns used by ops). */
const reader = (wb: Workbook, sid: string) => {
  const s = wb.getSheet(sid)!
  return (r: number, c: number): V => s.getValue(r, c)
}

export interface Check {
  /** Extra per-row column check (e.g. fill down U = 3*A); returns an error message or null. */
  extra?: (row: (c: number) => V, r: number) => string | null
  /**
   * The running-total column (perf T, mixed R): 'check' (default) = running total over the
   * non-blank rows; { refFrom: n } = valid above data row n, #REF! from it on (a delete removed the
   * cell the chain read: Excel shows #REF! down the rest of the chain); 'skip' = not checked (a
   * sort moves the relative chain formulas, so the chain is broken as in Excel).
   */
  chain?: 'check' | 'skip' | { refFrom: number }
}

const isRef = (v: V) => !!v && typeof v === 'object' && (v as { code?: string }).code === '#REF!'
const errOf = (v: V) => (v && typeof v === 'object' ? ((v as { code?: string }).code ?? JSON.stringify(v)) : null)

/** Validate every row of the scenario sheet; returns an error message or null. */
export function checkRelations(b: Built, name: ScenarioName, rowsNow: number, check: Check = {}): string | null {
  const get = reader(b.wb, b.sid)
  // The lookup table (mixed), read from the Lookup sheet as it is now: VLOOKUP(a, A:B, 2, FALSE) =
  // B of the first row whose A equals a; SUMIF(A, "<"&x, B) = sum of B over the rows with A < x.
  const first = new Map<number, number>()
  const pairs: [number, number][] = []
  if (b.lookupId) {
    const lk = b.wb.getSheet(b.lookupId)!
    for (let r = 0; r < LOOKUP_ROWS; r++) {
      const a = lk.getValue(r, 0), v = lk.getValue(r, 1)
      if (!isNum(a)) continue
      const bv = isNum(v) ? v : 0
      if (!first.has(a)) first.set(a, bv)
      pairs.push([a, bv])
    }
  }
  pairs.sort((x, y) => x[0] - y[0])
  const prefix = new Float64Array(pairs.length + 1)
  pairs.forEach(([, v], i) => (prefix[i + 1] = prefix[i] + v))
  const sumBelow = (x: number) => {
    let lo = 0, hi = pairs.length
    while (lo < hi) {
      const m = (lo + hi) >> 1
      if (pairs[m][0] < x) lo = m + 1
      else hi = m
    }
    return prefix[lo]
  }
  let running: number | null = null
  let dataRows = 0
  const colSums = new Float64Array(20)
  let last = rowsNow + 4
  while (last >= 0 && Array.from({ length: 20 }, (_, c) => get(last, c)).every(blank)) last--
  for (let r = 0; r <= last; r++) {
    const row = (c: number) => get(r, c)
    const vals = Array.from({ length: 20 }, (_, c) => row(c))
    if (vals.every(blank)) continue
    const n = (c: number) => (isNum(vals[c]) ? (vals[c] as number) : 0)
    const chainCol = name === 'perf' ? 19 : 17
    const chainState = check.chain ?? 'check'
    const chainRef = typeof chainState === 'object' && dataRows >= chainState.refFrom
    // Errors are wrong everywhere except: the broken chain (and the totals of that column), and a
    // mixed row whose A is not in the lookup table (S = #N/A, and the S total).
    const isTotals = name === 'mixed' && r === last
    for (const [c, v] of vals.entries()) {
      if (!errOf(v)) continue
      if (c === chainCol && (chainState === 'skip' || chainRef || (isTotals && typeof chainState === 'object'))) continue
      if (name === 'mixed' && c === 18 && (errOf(v) === '#N/A' || isTotals)) continue
      return `row ${r + 1} col ${c + 1}: error ${errOf(v)}`
    }
    // The mixed scenario's totals row: every column is the sum of the data above it.
    if (isTotals) {
      for (let c = 0; c < 20; c++) {
        if (c === chainCol && chainState !== 'check') continue
        if (c === 18 && Number.isNaN(colSums[18])) {
          if (errOf(vals[18]) !== '#N/A') return `totals row ${r + 1}: S total ${JSON.stringify(vals[18])} should be #N/A`
          continue
        }
        if (!close(n(c), colSums[c])) return `totals row ${r + 1} col ${c + 1}: ${n(c)} != ${colSums[c]}`
      }
      continue
    }
    if (chainRef && !isRef(vals[chainCol])) return `row ${r + 1}: running total ${JSON.stringify(vals[chainCol])} should be #REF! (chain broken above)`
    dataRows++
    if (name === 'perf') {
      if (!close(n(16), n(0) + n(1))) return `row ${r + 1}: Q ${n(16)} != A+B ${n(0) + n(1)}`
      if (!close(n(17), 2 * n(16))) return `row ${r + 1}: R ${n(17)} != 2Q`
      if (!close(n(18), n(0) + n(1) + n(2) + n(3))) return `row ${r + 1}: S ${n(18)} != SUM(A:D)`
      if (chainState === 'check' || (typeof chainState === 'object' && !chainRef)) {
        const t = (running ?? 0) + n(16)
        if (!close(n(19), t)) return `row ${r + 1}: T ${n(19)} != running total ${t}`
        running = n(19)
      }
    } else {
      let q = 0
      for (let c = 0; c < 16; c++) q += n(c)
      if (!close(n(16), q)) return `row ${r + 1}: Q ${n(16)} != SUM(A:P) ${q}`
      if (chainState === 'check' || (typeof chainState === 'object' && !chainRef)) {
        const t = (running ?? 0) + n(16)
        if (!close(n(17), t)) return `row ${r + 1}: R ${n(17)} != running total ${t}`
        running = n(17)
      }
      const a = vals[0]
      const lk = isNum(a) && first.has(a) ? first.get(a)! : null
      if (lk === null ? !(vals[18] && typeof vals[18] === 'object') : !close(n(18), lk)) return `row ${r + 1}: S ${JSON.stringify(vals[18])} != lookup ${lk}`
      if (!close(n(19), sumBelow(n(1)))) return `row ${r + 1}: T ${n(19)} != SUMIF ${sumBelow(n(1))}`
    }
    for (let c = 0; c < 20; c++) colSums[c] += c === 18 && errOf(vals[18]) ? NaN : n(c)
    const x = check.extra?.(row, r)
    if (x) return x
  }
  if (!dataRows) return 'no data rows'
  return null
}

export interface Fingerprint {
  rows: number
  cols: number
  nums: Float64Array
  other: Map<number, string>
}

/** Exact image of every value in rows 0..rows+4 of columns 0..cols-1 of the data sheet. */
export function fingerprint(b: Built, rowsNow: number, cols = 42): Fingerprint {
  const get = reader(b.wb, b.sid)
  const rows = rowsNow + 5
  const nums = new Float64Array(rows * cols)
  const other = new Map<number, string>()
  for (let r = 0; r < rows; r++)
    for (let c = 0; c < cols; c++) {
      const v = get(r, c)
      const i = r * cols + c
      if (isNum(v)) nums[i] = v
      else {
        nums[i] = NaN
        if (v !== null && v !== undefined) other.set(i, JSON.stringify(v))
      }
    }
  return { rows, cols, nums, other }
}

/** First difference between two fingerprints, or null. */
export function sameFingerprint(a: Fingerprint, b: Fingerprint): string | null {
  if (a.rows !== b.rows || a.cols !== b.cols) return `shape ${a.rows}x${a.cols} vs ${b.rows}x${b.cols}`
  for (let i = 0; i < a.nums.length; i++) {
    const x = a.nums[i], y = b.nums[i]
    const ok = Number.isNaN(x) ? Number.isNaN(y) && a.other.get(i) === b.other.get(i) : x === y || close(x, y)
    if (!ok) return `R${Math.floor(i / a.cols) + 1}C${(i % a.cols) + 1}: ${Number.isNaN(x) ? a.other.get(i) ?? 'blank' : x} vs ${Number.isNaN(y) ? b.other.get(i) ?? 'blank' : y}`
  }
  return null
}
