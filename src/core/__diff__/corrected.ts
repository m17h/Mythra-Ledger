/**
 * The CORRECTED reference evaluator: v1's own engine re-evaluating one formula against v1's inputs,
 * with v1's known value bugs neutralised (nothing in src/reference is edited; the patches are
 * temporary and instance- / class-level, restored before returning):
 *  - explicit-range clipping: every SheetState's used extent (maxRow / maxCol, which v1 clips the
 *    END of every materialised range to) is raised past every range the formula names;
 *  - blank-in-array-is-#N/A: v1's Matrix.fromRows pads null with #N/A; live keeps null (blank)
 *    and pads only ragged rows. Swapped for live's semantics during the call;
 *  - open-ended clipping extent: A:A / 1:1 / A2:A1048576 are rewritten to live's rule (Engine
 *    semantics 2: up to the last used cell inside the range's own columns / rows, spilled values
 *    included, never before its first row / column), read from LIVE's snapshot.
 *
 * Used by the allowlist (knownReferenceBugs.ts) to require a corrected result for every excused
 * cell: a known v1 bug may only excuse a difference when v1 itself, with that bug neutralised,
 * produces live's result.
 */
import type { WB } from './impl'
import type { Snapshot } from './snapshot'
import { tokenize } from '../../reference/v1/core/engine/tokenizer'
import { ERR as V1_ERR, Matrix as V1Matrix } from '../../reference/v1/core/engine/values'

const MAX_R = 1_048_575
const MAX_C = 16_383
/** Extra rows / cols the patched extent reaches past every named range (OFFSET results). */
const MARGIN = 64

const colLetters = (c: number) => {
  let s = ''
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
  return s
}
const colIndex = (letters: string) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1

/** Live's Matrix.fromRows: blanks stay blank, only ragged rows are padded with #N/A. */
function fixedFromRows(rows: unknown[][]): V1Matrix {
  const r = rows.length
  let c = 0
  for (const x of rows) if (x.length > c) c = x.length
  const data: unknown[] = new Array(r * c)
  for (let i = 0; i < r; i++) {
    const row = rows[i]
    for (let j = 0; j < c; j++) {
      const v = row[j]
      data[i * c + j] = v === undefined ? V1_ERR.NA : v
    }
  }
  return new V1Matrix(r, c, data as never)
}

/** Last used row in columns c1..c2 / last used column in rows r1..r2 of a sheet, from a snapshot. */
function lastUsed(snap: Snapshot, sheet: number, axis: 'row' | 'col', lo: number, hi: number): number {
  let m = -1
  for (const key of Object.keys(snap.sheets[sheet]?.cells ?? {})) {
    const x = /^([A-Z]+)(\d+)$/.exec(key)!
    const row = Number(x[2]) - 1, col = colIndex(x[1])
    if (axis === 'row' ? col >= lo && col <= hi && row > m : row >= lo && row <= hi && col > m) m = axis === 'row' ? row : col
  }
  return m
}

export interface RewriteContext {
  here: number
  sheets: { name: string }[]
  /** Defined-name formula visible from a sheet (sheet scope first). */
  name: (here: number, upper: string) => string | undefined
  /** LIVE snapshot (live's own-extent rule reads it). */
  live: Snapshot
}

/**
 * The formula text with every open-ended reference replaced by the explicit range live
 * materialises, and defined names inlined (parenthesised) so their references are rewritten too.
 * Also returns the furthest row / column any reference reaches (for the extent patch).
 */
export function rewriteOpenEnded(text: string, rc: RewriteContext, depth = 0): { text: string; maxRow: number; maxCol: number } {
  let out = ''
  let pos = 0
  let maxRow = 0, maxCol = 0
  for (const t of tokenize(text)) {
    if (t.type === 'name' && depth < 2) {
      const f = rc.name(rc.here, String(t.value ?? t.text).toUpperCase())
      if (f === undefined) continue
      const inner = rewriteOpenEnded(f, rc, depth + 1)
      out += text.slice(pos, t.start) + '(' + inner.text + ')'
      pos = t.end
      maxRow = Math.max(maxRow, inner.maxRow)
      maxCol = Math.max(maxCol, inner.maxCol)
      continue
    }
    if (t.type !== 'ref' || !t.ref || t.ref.kind === 'error') continue
    const ref = t.ref
    const sheet = ref.sheet === undefined ? rc.here : rc.sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet!.toLowerCase())
    let r1 = ref.r1, r2 = ref.r2, c1 = ref.c1, c2 = ref.c2
    const toLastRow = ref.kind === 'cols' || (ref.kind === 'range' && Math.max(r1, r2) >= MAX_R)
    const toLastCol = ref.kind === 'rows' || (ref.kind === 'range' && Math.max(c1, c2) >= MAX_C)
    if (ref.kind === 'cols') (r1 = 0), (r2 = MAX_R)
    if (ref.kind === 'rows') (c1 = 0), (c2 = MAX_C)
    if ((toLastRow || toLastCol) && sheet >= 0 && !ref.sheet2) {
      const lo = Math.min(r1, r2), lc = Math.min(c1, c2)
      if (toLastRow) r2 = Math.max(lo, lastUsed(rc.live, sheet, 'row', Math.min(c1, c2), Math.max(c1, c2)))
      if (toLastCol) c2 = Math.max(lc, lastUsed(rc.live, sheet, 'col', Math.min(r1, r2), Math.max(r1, r2)))
      // INDEX(<open-ended ref>, n[, m]) never materialises its reference (live: dims of the whole
      // range, engine semantics 2 applies to materialised ranges only): the rewrite must still reach
      // the row / column it picks.
      const idx = /\bINDEX\(\s*$/i.test(text.slice(0, t.start)) ? /^\s*,\s*(\d+)\s*(?:,\s*(\d+)\s*)?\)/.exec(text.slice(t.end)) : null
      if (idx) {
        const n = Number(idx[1]), k = idx[2] === undefined ? undefined : Number(idx[2])
        const oneRow = ref.kind === 'rows' && Math.min(r1, r2) === Math.max(r1, r2) && k === undefined
        if (toLastRow && !oneRow && n > 0) r2 = Math.max(r2, lo + n - 1)
        if (toLastCol && (oneRow ? n : (k ?? 0)) > 0) c2 = Math.max(c2, lc + (oneRow ? n : k!) - 1)
      }
      r1 = lo
      c1 = lc
      const bang = t.text.lastIndexOf('!')
      const prefix = bang >= 0 ? t.text.slice(0, bang + 1) : ''
      out += text.slice(pos, t.start) + `${prefix}${colLetters(c1)}${r1 + 1}:${colLetters(c2)}${r2 + 1}`
      pos = t.end
    }
    maxRow = Math.max(maxRow, Math.max(r1, r2) >= MAX_R ? 0 : Math.max(r1, r2))
    maxCol = Math.max(maxCol, Math.max(c1, c2) >= MAX_C ? 0 : Math.max(c1, c2))
  }
  return { text: out + text.slice(pos), maxRow, maxCol }
}

type V1Engine = {
  evaluate: (f: string, sheetId: string, at: { row: number; col: number }) => unknown
  states?: Map<string, { maxRow: number; maxCol: number }>
}

export interface CorrectedOptions {
  /** Neutralise v1's used-extent clipping (default true). */
  extent?: boolean
  /** Neutralise v1's blank -> #N/A in array results (default true). */
  blanks?: boolean
  /** Rewrite open-ended references to live's rule (default true). */
  openEnded?: boolean
}

/**
 * Evaluate `text` (no leading "=") at (row, col) of sheet `sheet` with the REFERENCE engine of
 * `wb` (a v1 workbook), its known bugs neutralised. Returns the scalar / 2-D result as a cell
 * holding it would show (blank -> 0), or undefined if evaluation threw.
 */
export function correctedEval(wb: WB, text: string, sheet: number, row: number, col: number, rc: RewriteContext, opts: CorrectedOptions = {}): unknown {
  const engine = wb.engine as unknown as V1Engine | null
  const target = wb.sheets[sheet]
  if (!engine?.evaluate || !target) return undefined
  const rw = rewriteOpenEnded(text, { ...rc, here: sheet })
  const formula = opts.openEnded === false ? text : rw.text
  const saved: [{ maxRow: number; maxCol: number }, number, number][] = []
  if (opts.extent !== false && engine.states) {
    for (const ss of engine.states.values()) {
      saved.push([ss, ss.maxRow, ss.maxCol])
      ss.maxRow = Math.max(ss.maxRow, Math.min(MAX_R, rw.maxRow + MARGIN))
      ss.maxCol = Math.max(ss.maxCol, Math.min(MAX_C, rw.maxCol + MARGIN))
    }
  }
  const M = V1Matrix as unknown as { fromRows: (rows: unknown[][]) => V1Matrix }
  const orig = M.fromRows
  if (opts.blanks !== false) M.fromRows = fixedFromRows
  try {
    return engine.evaluate(formula, target.id, { row, col })
  } catch {
    return undefined
  } finally {
    M.fromRows = orig
    for (const [ss, r, c] of saved) {
      ss.maxRow = r
      ss.maxCol = c
    }
  }
}
