/**
 * What differs between two workbooks: the older and the newer state of the same file. Cells are
 * compared by what was entered (value or formula), not by what formulas result in: a changed input
 * would otherwise drag every total along. Rows and columns that were inserted or deleted are found
 * first (lines.ts), and the formulas of the older state are read as Excel would have moved them.
 */
import { editText } from '../commands'
import { adjustFormulaLines } from '../engine/adjust'
import { formatRefInfo, tokenize } from '../engine/tokenizer'
import { showLinks } from '../links/text'
import { cellKey, keyToAddress, quoteSheetName } from '../model/address'
import { tableBox } from '../model/dataTable'
import type { Sheet } from '../model/sheet'
import type { Cell, ErrorValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { findMoves, hashText, type LineChange, type Mark, type Moves } from './lines'
import { bookSettings, sheetSettings } from './settings'

/** `was` / `now`: as the formula bar shows it; absent: empty. `from`: where the cell was, when rows or columns before it came or went. */
export interface CellChange { row: number; col: number; was?: string; now?: string; from?: { row: number; col: number } }
/** `cells`: with contents, in these rows or columns; `text`: what the first of them has. */
export interface LinesChanged extends LineChange { cells: number; text: string }
export interface SheetDiff {
  /** The name it has now (a removed one: had). */
  name: string
  was?: string
  change: 'added' | 'removed' | 'changed'
  /** Cells with other contents, without those of inserted and deleted rows and columns. */
  cells: number
  /** Cells with the same contents and another format. */
  formats: number
  /** The first of the changed cells, from the top. */
  changes: CellChange[]
  /** Rows and columns inserted or deleted, the first `LINES_LISTED` of them. */
  lines: LinesChanged[]
  /** How many rows and columns that are, those not listed too. */
  inserted: { rows: number; cols: number }
  deleted: { rows: number; cols: number }
  /** What else is different, in short: sizes, charts, settings. */
  other: string[]
}
export const LINES_LISTED = 200
export interface BookDiff { cells: number; formats: number; sheets: SheetDiff[]; /** Defined names that were added, removed or changed. */ names: string[]; /** Changed cells beyond those listed. */ more: number; /** Different settings of the workbook, in short. */ other: string[] }

/** What a format says by saying nothing. */
const DEFAULTS: Record<string, unknown> = { numberFormat: 'General', pattern: 'solid', locked: true, horizontal: 'general', vertical: 'bottom', indent: 0, rotation: 0 }
const canonical = (v: unknown): string => {
  if (typeof v === 'string') return JSON.stringify(/^#[0-9a-f]{6}$/i.test(v) ? v.toUpperCase() : v)
  if (Array.isArray(v)) return `[${v.map(canonical).join()}]`
  if (!v || typeof v !== 'object') return JSON.stringify(v) ?? ''
  return `{${Object.entries(v).map(([k, x]): [string, string] => [k, k === 'underline' && x === true ? '"single"' : x === undefined || x === false || DEFAULTS[k] === x ? '' : canonical(x)]).filter(([, x]) => x && x !== '{}').sort(([a], [b]) => (a < b ? -1 : 1)).map(([k, x]) => `${k}:${x}`).join()}}`
}
/** Looks of a style id, as text two workbooks can be compared by. */
function looks(wb: Workbook): (id: number | undefined) => string {
  const memo = new Map<number, string>()
  return (id) => {
    if (!id) return ''
    let t = memo.get(id)
    if (t === undefined) {
      // How a file writes a format is not what it looks like.
      const { native: _n, ...style } = wb.styles.get(id), text = canonical(style)
      memo.set(id, (t = text === '{}' ? '' : text))
    }
    return t
  }
}
/** An error, a picture, or a stock or place, which has another number in every file. */
const rich = (v: ErrorValue): string => canonical(v.data ? { ...v, data: v.data.text } : v)
/** Something the user entered, not what an array or a data table shows there. */
const entered = (c: Cell | undefined): Cell | undefined => (!c || (c.formula === undefined && (c.value === null || c.spillParent)) || (tableBox(c) && c.formula === undefined) ? undefined : c)
type Follow = (formula: string) => string
const input = (wb: Workbook, c: Cell, follow?: Follow): unknown => (c.formula !== undefined ? `=${showLinks(wb.links, follow ? follow(c.formula) : c.formula)}${c.arrayRange ? '{}' : ''}` : c.value !== null && typeof c.value === 'object' ? rich(c.value) : c.value)
const same = (a: Workbook, x: Cell, b: Workbook, y: Cell, follow?: Follow): boolean => {
  if (x.formula === undefined && y.formula === undefined && typeof x.value !== 'object' && typeof y.value !== 'object') return x.value === y.value
  // A text that looks like the formula is not the formula.
  return (x.formula === undefined) === (y.formula === undefined) && (input(a, x) === input(b, y) || (!!follow && input(a, x, follow) === input(b, y)))
}
const shown = (wb: Workbook, c: Cell): string => editText(c, wb.styles.get(c.styleId ?? 0).numberFormat, wb.links).slice(0, 1000)

/** Sheets that belong together: by name, then renamed ones by their place when most of what they hold is the same. */
function pairs(old: Workbook, now: Workbook): [Sheet | undefined, Sheet | undefined][] {
  const byName = new Map(old.sheets.map((s) => [s.name.toLowerCase(), s])), out: [Sheet | undefined, Sheet | undefined][] = []
  for (const s of now.sheets) { const o = byName.get(s.name.toLowerCase()); out.push([o, s]); if (o) byName.delete(s.name.toLowerCase()) }
  for (const p of out) {
    if (p[0] || !p[1]) continue
    for (const [k, o] of byName) {
      let equal = 0, all = 0
      for (const [key, c] of o.cells) {
        if (!entered(c)) continue
        const n = entered(p[1].cells.peek(key))
        if (n && same(old, c, now, n)) equal++
        if (++all >= 2000) break
      }
      if (all && equal / all >= 0.6) { p[0] = o; byName.delete(k); break }
    }
  }
  return [...out, ...[...byName.values()].map((o): [Sheet, undefined] => [o, undefined])]
}

/** Formulas of the older workbook with the names its sheets have now. */
export function followRenames(old: Workbook, now: Workbook): Follow | undefined { return follower(pairs(old, now)) }

const NONE: Moves = {}
/** What a formula says without the lines it names: inserting a row changes none of it. */
function outline(formula: string, memo: Map<string, number>): number {
  let h = memo.get(formula)
  if (h === undefined) memo.set(formula, (h = hashText(tokenize(formula).map((t) => (t.type === 'ref' ? '§' : t.text.toUpperCase())).join(''))))
  return h
}
function marks(s: Sheet, memo: Map<string, number>): Mark[] {
  const out: Mark[] = []
  for (const [key, raw] of s.cells) {
    const c = entered(raw)
    if (c) out.push({ ...keyToAddress(key), hash: c.formula !== undefined ? outline(c.formula, memo) ^ 1 : hashText(c.value !== null && typeof c.value === 'object' ? rich(c.value) : `${typeof c.value}${c.value}`) })
  }
  return out
}
/** Is there more than one difference by address? Only then it is worth looking for inserted lines. */
function mayHaveMoved(old: Workbook, o: Sheet, now: Workbook, n: Sheet, follow?: Follow): boolean {
  let diff = 0
  for (const [key, raw] of n.cells) { const c = entered(raw), w = entered(o.cells.peek(key)); if ((c ? !w || !same(old, w, now, c, follow) : !!w) && ++diff > 1) return true }
  for (const [key, raw] of o.cells) if (!n.cells.has(key) && entered(raw) && ++diff > 1) return true
  return false
}
/** Sheets that belong together, the lines that came and went in each, and formulas of the older workbook as they would read now. */
export interface Carried { paired: [Sheet | undefined, Sheet | undefined][]; moves: Map<Sheet, Moves>; formula(f: string, on: Sheet): string }
export function carry(old: Workbook, now: Workbook): Carried {
  const paired = pairs(old, now), names = follower(paired), moves = new Map<Sheet, Moves>(), memo = new Map<string, number>()
  for (const [o, n] of paired) if (o && n && !o.props.chartSheet && mayHaveMoved(old, o, now, n, names)) { const m = findMoves(marks(o, memo), marks(n, memo)); if (m.rows || m.cols) moves.set(o, m) }
  const ids = moves.size ? new Map(old.sheets.map((s) => [s.name.toLowerCase(), s])) : null
  return {
    paired, moves,
    formula: (f, on) => {
      const moved = ids ? adjustFormulaLines(f, (name) => { const s = name === undefined ? on : ids.get(name.toLowerCase()); return s && moves.get(s) }) : f
      return names ? names(moved) : moved
    }
  }
}
function follower(list: [Sheet | undefined, Sheet | undefined][]): Follow | undefined {
  const names = new Map(list.flatMap(([o, n]): [string, string][] => (o && n && o.name !== n.name ? [[o.name.toLowerCase(), n.name]] : [])))
  if (!names.size) return undefined
  const to = (s: string | undefined) => (s === undefined ? undefined : names.get(s.toLowerCase()) ?? s)
  return (f) => {
    const low = f.toLowerCase()
    if (![...names.keys()].some((k) => low.includes(k.replaceAll("'", "''")))) return f
    return tokenize(f).map((t) => (t.type === 'ref' && t.ref?.sheet !== undefined ? formatRefInfo({ ...t.ref, sheet: to(t.ref.sheet), ...(t.ref.sheet2 === undefined ? {} : { sheet2: to(t.ref.sheet2) }) }, quoteSheetName) : t.text)).join('')
  }
}

/** What a line has, in a few words. */
function lineText(wb: Workbook, cells: [number, Cell][]): string { return cells.sort(([a], [b]) => a - b).slice(0, 8).map(([, c]) => shown(wb, c).slice(0, 60)).join(', ').slice(0, 200) }

/** `limit`: how many changed cells are listed at most; all are counted. */
export function compareBooks(old: Workbook, now: Workbook, limit = 5000): BookDiff {
  const oldLooks = looks(old), nowLooks = looks(now), sheets: SheetDiff[] = [], carried = carry(old, now)
  let left = limit, more = 0
  for (const [o, n] of carried.paired) {
    const m = (o && carried.moves.get(o)) ?? NONE, follow = o && ((f: string) => carried.formula(f, o))
    /** Address in the older sheet; -1 for a cell of an inserted line. */
    const before = (key: number): number => {
      if (m === NONE) return key
      const a = keyToAddress(key), row = m.rows ? m.rows.was(a.row) : a.row, col = m.cols ? m.cols.was(a.col) : a.col
      return row < 0 || col < 0 ? -1 : cellKey(row, col)
    }
    const after = (key: number): number => {
      if (m === NONE) return key
      const a = keyToAddress(key), row = m.rows ? m.rows.now(a.row) : a.row, col = m.cols ? m.cols.now(a.col) : a.col
      return row < 0 || col < 0 ? -1 : cellKey(row, col)
    }
    const keys: number[] = [], change = !o ? 'added' : !n ? 'removed' : 'changed'
    const { lines, inserted, deleted, note } = lineList(m)
    let formats = 0
    if (n) for (const [key, raw] of n.cells) {
      const c = entered(raw), k = before(key)
      if (k < 0) { if (c) note('inserted', key, c); continue }
      const was = o?.cells.peek(k), w = entered(was)
      if (c ? !w || !same(old, w, now, c, follow) : w) keys.push(key)
      else if (oldLooks(was?.styleId) !== nowLooks(raw.styleId)) formats++
    }
    if (o) for (const [key, raw] of o.cells) {
      const k = after(key)
      if (k < 0) { const c = entered(raw); if (c) note('deleted', key, c); continue }
      if (n?.cells.has(k)) continue
      if (entered(raw)) keys.push(k)
      else if (n && oldLooks(raw.styleId)) formats++
    }
    const other = o && n ? sheetSettings(o, n, m, follow!) : []
    if (change === 'changed' && !keys.length && !formats && !lines.length && !other.length && o!.name === n!.name) continue
    keys.sort((a, b) => a - b)
    const listed = keys.slice(0, left)
    left -= listed.length
    more += keys.length - listed.length
    sheets.push({
      name: (n ?? o!).name, ...(o && n && o.name !== n.name ? { was: o.name } : {}), change, cells: keys.length, formats: change === 'removed' ? 0 : formats,
      changes: listed.map((key) => {
        const k = before(key), w = entered(o?.cells.peek(k)), c = entered(n?.cells.peek(key))
        return { ...keyToAddress(key), ...(w ? { was: shown(old, w.formula === undefined || m === NONE && !carried.moves.size ? w : { ...w, formula: follow!(w.formula) }) } : {}), ...(c ? { now: shown(now, c) } : {}), ...(k !== key ? { from: keyToAddress(k) } : {}) }
      }),
      lines: lines.slice(0, LINES_LISTED).map(({ first, ...l }) => ({ ...l, text: lineText(l.change === 'inserted' ? now : old, first) })), inserted, deleted, other
    })
  }
  return { cells: sheets.reduce((t, s) => t + s.cells, 0), formats: sheets.reduce((t, s) => t + s.formats, 0), sheets, names: changedNames(old, now, carried), more, other: bookSettings(old, now, carried.paired) }
}

/** The inserted and deleted lines, and a way to say which cells are in them. */
function lineList(m: Moves) {
  const lines = [...(m.rows?.changes('row') ?? []), ...(m.cols?.changes('col') ?? [])].map((l) => ({ ...l, cells: 0, first: [] as [number, Cell][] }))
  const count = (change: LineChange['change']) => { const of = (axis: LineChange['axis']) => lines.reduce((t, l) => (l.change === change && l.axis === axis ? t + l.count : t), 0); return { rows: of('row'), cols: of('col') } }
  const groups = new Map<string, typeof lines>()
  const by = (change: string, axis: string) => { const k = change + axis; let g = groups.get(k); if (!g) groups.set(k, (g = lines.filter((l) => l.change === change && l.axis === axis))); return g }
  return {
    lines, inserted: count('inserted'), deleted: count('deleted'),
    note: (change: LineChange['change'], key: number, c: Cell): void => {
      const a = keyToAddress(key)
      for (const axis of ['row', 'col'] as const) {
        const list = by(change, axis)
        let lo = 0, hi = list.length - 1
        while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (list[mid].at <= a[axis]) lo = mid; else hi = mid - 1 }
        const l = list[lo]
        if (!l || a[axis] < l.at || a[axis] >= l.at + l.count) continue
        l.cells++
        if (a[axis] === l.at) l.first.push([axis === 'row' ? a.col : a.row, c])
        return
      }
    }
  }
}

function changedNames(old: Workbook, now: Workbook, carried: Carried): string[] {
  const nowName = new Map(carried.paired.map(([o, n]) => [o, n?.name]))
  const list = (wb: Workbook, then: boolean) => new Map(wb.names.filter((n) => !n.hidden).map((n) => {
    const on = n.scopeSheetId ? wb.getSheet(n.scopeSheetId) : undefined
    return [`${on ? `${(then && nowName.get(on)) || on.name}!` : ''}${n.name}`, showLinks(wb.links, then ? carried.formula(n.formula, on ?? wb.sheets[0]) : n.formula)]
  }))
  const a = list(old, true), b = list(now, false)
  return [...new Set([...a.keys(), ...b.keys()])].filter((k) => a.get(k) !== b.get(k)).sort().slice(0, 200)
}
