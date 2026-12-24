/**
 * Implementation-independent snapshot of everything observable about a workbook, and a diff of
 * two snapshots.
 *
 * Normalisation (so that legitimate representation changes don't count as behaviour changes):
 *  - Generated ids (`sheet_…`, `pivot_…`, `spark_…`) are replaced by canonical ids: sheets by their
 *    position, any other id by first appearance in a key-sorted walk.
 *  - Style ids are replaced by the resolved style (style *equivalence*, not id equality).
 *  - Cells with no value, formula, style, array range or spill are treated as absent.
 *  - Error values compare by code only (messages are UI text).
 *  - Merges compare as a set; everything else in order.
 *  - Numbers compare with a 1e-9 relative tolerance (summation order may legitimately change).
 */
import type { WB } from './impl'
import type { Cell, CellStyle, CellValue } from '../model'

const MAX_COLS = 16_384
/** newId(): `${prefix}_${8 random chars}${counter base36}` */
const ID_RE = /^[a-z]+_[0-9a-z]{9,}$/

const colLetters = (c: number) => {
  let s = ''
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
  return s
}
const a1 = (key: number) => {
  const row = Math.floor(key / MAX_COLS)
  return colLetters(key - row * MAX_COLS) + (row + 1)
}

export interface Snapshot {
  sheets: SheetSnap[]
  names: unknown
  props: unknown
  history: { canUndo: boolean; canRedo: boolean; undoLabel?: string; redoLabel?: string }
}

interface SheetSnap {
  name: string
  props: unknown
  cells: Record<string, unknown>
  rows: Record<string, unknown>
  cols: Record<string, unknown>
  comments: Record<string, unknown>
  links: Record<string, unknown>
}

/**
 * A style as a canonical string, with the default-valued parts dropped (empty objects, General
 * number format, general horizontal alignment): v1 prunes some of them and live others, and the
 * reference's stand-in for live's explicit default (resync.ts DEFAULT_MARKER) becomes "{}".
 */
export function stableStyle(s: CellStyle): string {
  const prune = (v: unknown, key = ''): unknown => {
    if (!v || typeof v !== 'object' || Array.isArray(v)) return v
    const out: Record<string, unknown> = {}
    for (const [k, x] of Object.entries(v)) {
      if (x === undefined || x === null) continue
      if (key === '' && k === 'numberFormat' && x === 'General') continue
      if (key === 'alignment' && k === 'horizontal' && x === 'general') continue
      const y = prune(x, k)
      if (y && typeof y === 'object' && !Array.isArray(y) && !Object.keys(y).length) continue
      out[k] = y
    }
    return out
  }
  return JSON.stringify(sortKeys(prune(s)))
}

function sortKeys(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(sortKeys)
  if (v && typeof v === 'object') {
    const out: Record<string, unknown> = {}
    for (const k of Object.keys(v).sort()) {
      const x = (v as Record<string, unknown>)[k]
      if (x !== undefined) out[k] = sortKeys(x)
    }
    return out
  }
  return v
}

export function normValue(v: CellValue | undefined): unknown {
  if (v === undefined || v === null) return null
  if (typeof v === 'object') return { error: v.code }
  if (typeof v === 'number') return Object.is(v, -0) ? 0 : v
  return v
}

export function snapshot(wb: WB): Snapshot {
  const ids = new Map<string, string>()
  wb.sheets.forEach((s, i) => ids.set(s.id, `#sheet${i}`))
  let next = 0
  const canon = (v: unknown): unknown => {
    if (typeof v === 'string') {
      if (!ID_RE.test(v)) return v
      let c = ids.get(v)
      if (!c) ids.set(v, (c = `#id${next++}`))
      return c
    }
    if (Array.isArray(v)) return v.map(canon)
    if (v && typeof v === 'object') {
      const out: Record<string, unknown> = {}
      for (const k of Object.keys(v).sort()) {
        const x = (v as Record<string, unknown>)[k]
        if (x !== undefined) out[k] = canon(x)
      }
      return out
    }
    return v
  }
  const style = (id: number | undefined) => (id ? stableStyle(wb.styles.get(id)) : '')

  const sheets = wb.sheets.map((s): SheetSnap => {
    const cells: Record<string, unknown> = {}
    const keys = [...s.cells.keys()].sort((a, b) => a - b)
    for (const k of keys) {
      const c: Cell = s.cells.get(k)!
      const st = style(c.styleId)
      const v = normValue(c.value)
      if (v === null && c.formula === undefined && !st && !c.arrayRange && !c.spillParent) continue
      // Copies, never references: the live model may update these objects in place later (a snapshot
      // taken before a step must keep showing the state before it).
      const o: Record<string, unknown> = { v: v !== null && typeof v === 'object' ? structuredClone(v) : v }
      if (c.formula !== undefined) o.f = c.formula
      if (st) o.st = st
      if (c.arrayRange) o.ar = structuredClone(c.arrayRange)
      if (c.spillParent) o.sp = { row: c.spillParent.row, col: c.spillParent.col }
      cells[a1(k)] = o
    }
    const lines = (sizes: Map<number, number>, hidden: Set<number>, styles: Map<number, number>) => {
      const out: Record<string, unknown> = {}
      const all = new Set([...sizes.keys(), ...hidden, ...styles.keys()])
      for (const i of [...all].sort((a, b) => a - b)) {
        const o: Record<string, unknown> = {}
        if (sizes.has(i)) o.size = sizes.get(i)
        if (hidden.has(i)) o.hidden = true
        const st = style(styles.get(i))
        if (st) o.st = st
        if (Object.keys(o).length) out[i] = o
      }
      return out
    }
    const keyed = (m: Map<number, unknown>) => {
      const out: Record<string, unknown> = {}
      for (const k of [...m.keys()].sort((a, b) => a - b)) out[a1(k)] = canon(m.get(k))
      return out
    }
    const props = { ...s.props, merges: [...s.props.merges].map((m) => JSON.stringify(m)).sort() }
    // Column names at the last refresh (pivot/kept.ts) are only for saving; v1 has no such note.
    if (props.pivots) props.pivots = props.pivots.map((p) => ({ ...p, source: Object.fromEntries(Object.entries(p.source).filter(([k]) => k !== 'fields')) as typeof p.source }))
    return {
      name: s.name,
      props: canon(props),
      cells,
      rows: lines(s.rowHeights, s.hiddenRows, s.rowStyles),
      cols: lines(s.colWidths, s.hiddenCols, s.colStyles),
      comments: keyed(s.comments),
      links: keyed(s.hyperlinks)
    }
  })
  return {
    sheets,
    names: canon(wb.names),
    // v1 does not know which sheet, cell and place a file was saved at (windows).
    // The default font is a theme font since themes have a model; v1 only has its name and size.
    props: canon({ ...wb.props, windows: undefined, defaultFont: { name: wb.props.defaultFont.name, size: wb.props.defaultFont.size } }),
    history: { canUndo: wb.canUndo, canRedo: wb.canRedo, undoLabel: wb.undoLabel, redoLabel: wb.redoLabel }
  }
}

/**
 * Numeric equality with a 1e-9 relative tolerance — only between two FINITE numbers. NaN equals only
 * NaN; ±Infinity equals only itself (|1 - Infinity| <= 1e-9 * Infinity would otherwise pass).
 */
export const sameNumber = (a: number, b: number) =>
  a === b || (Number.isNaN(a) && Number.isNaN(b)) || (Number.isFinite(a) && Number.isFinite(b) && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b)))
const close = sameNumber

/** One difference: the value at `path` in each snapshot (undefined = absent). */
export interface DiffEntry {
  path: string
  ref: unknown
  live: unknown
}

/** Structured differences between two snapshots (at most `limit`). */
export function diffEntries(ref: unknown, live: unknown, limit = Infinity): DiffEntry[] {
  const out: DiffEntry[] = []
  const walk = (a: unknown, b: unknown, path: string) => {
    if (out.length >= limit) return
    if (typeof a === 'number' && typeof b === 'number') {
      if (!close(a, b)) out.push({ path, ref: a, live: b })
      return
    }
    if (a === b) return
    if (a && b && typeof a === 'object' && typeof b === 'object' && Array.isArray(a) === Array.isArray(b)) {
      if (Array.isArray(a) && Array.isArray(b)) {
        if (a.length !== b.length) out.push({ path: `${path}.length`, ref: a.length, live: b.length })
        for (let i = 0; i < Math.min(a.length, b.length); i++) walk(a[i], b[i], `${path}[${i}]`)
        return
      }
      const ka = Object.keys(a), kb = Object.keys(b)
      const keys = [...new Set([...ka, ...kb])]
      for (const k of keys) walk((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k], `${path}.${k}`)
      return
    }
    out.push({ path, ref: a, live: b })
  }
  walk(ref, live, '$')
  return out
}

const show = (v: unknown) => (v === undefined ? '(absent)' : JSON.stringify(v))
export const formatDiff = (d: DiffEntry) => `${d.path}: ref=${show(d.ref)} live=${show(d.live)}`

/** Paths where the two snapshots differ (at most `limit`), as human-readable lines. */
export function diffSnapshots(ref: unknown, live: unknown, limit = 12): string[] {
  return diffEntries(ref, live, limit).map(formatDiff)
}

/** True when two diff paths refer to the same thing or one contains the other. */
export function pathsOverlap(a: string, b: string): boolean {
  if (a === b) return true
  const [s, l] = a.length < b.length ? [a, b] : [b, a]
  return l.startsWith(s) && (l[s.length] === '.' || l[s.length] === '[')
}
