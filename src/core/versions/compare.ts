/**
 * What differs between two workbooks: the older and the newer state of the same file. Cells are
 * compared by address and by what was entered (value or formula), not by what formulas result in:
 * a changed input would otherwise drag every total along.
 */
import { editText } from '../commands'
import { formatRefInfo, tokenize } from '../engine/tokenizer'
import { showLinks } from '../links/text'
import { keyToAddress, quoteSheetName } from '../model/address'
import { tableBox } from '../model/dataTable'
import type { Sheet } from '../model/sheet'
import type { Cell } from '../model/types'
import type { Workbook } from '../model/workbook'

/** `was` / `now`: as the formula bar shows it; absent: empty. */
export interface CellChange { row: number; col: number; was?: string; now?: string }
export interface SheetDiff {
  /** The name it has now (a removed one: had). */
  name: string
  was?: string
  change: 'added' | 'removed' | 'changed'
  /** Cells with other contents. */
  cells: number
  /** Cells with the same contents and another format. */
  formats: number
  /** The first of the changed cells, from the top. */
  changes: CellChange[]
}
export interface BookDiff { cells: number; formats: number; sheets: SheetDiff[]; /** Defined names that were added, removed or changed. */ names: string[]; /** Changed cells beyond those listed. */ more: number }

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
/** Something the user entered, not what an array or a data table shows there. */
const entered = (c: Cell | undefined): Cell | undefined => (!c || (c.formula === undefined && (c.value === null || c.spillParent)) || (tableBox(c) && c.formula === undefined) ? undefined : c)
type Follow = (formula: string) => string
const input = (wb: Workbook, c: Cell, follow?: Follow): unknown => (c.formula !== undefined ? `=${showLinks(wb.links, follow ? follow(c.formula) : c.formula)}${c.arrayRange ? '{}' : ''}` : c.value !== null && typeof c.value === 'object' ? canonical(c.value) : c.value)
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

/** `limit`: how many changed cells are listed at most; all are counted. */
export function compareBooks(old: Workbook, now: Workbook, limit = 5000): BookDiff {
  const oldLooks = looks(old), nowLooks = looks(now), sheets: SheetDiff[] = [], paired = pairs(old, now), follow = follower(paired)
  let left = limit, more = 0
  for (const [o, n] of paired) {
    const keys: number[] = []
    let formats = 0
    if (n) for (const [key, raw] of n.cells) {
      const c = entered(raw), was = o?.cells.peek(key), w = entered(was)
      if (c ? !w || !same(old, w, now, c, follow) : w) keys.push(key)
      else if (oldLooks(was?.styleId) !== nowLooks(raw.styleId)) formats++
    }
    if (o) for (const [key, raw] of o.cells) {
      if (n?.cells.has(key)) continue
      if (entered(raw)) keys.push(key)
      else if (n && oldLooks(raw.styleId)) formats++
    }
    const change = !o ? 'added' : !n ? 'removed' : 'changed'
    if (change === 'changed' && !keys.length && !formats && o!.name === n!.name) continue
    keys.sort((a, b) => a - b)
    const listed = keys.slice(0, left)
    left -= listed.length
    more += keys.length - listed.length
    sheets.push({
      name: (n ?? o!).name, ...(o && n && o.name !== n.name ? { was: o.name } : {}), change, cells: keys.length, formats: change === 'removed' ? 0 : formats,
      changes: listed.map((key) => {
        const w = entered(o?.cells.peek(key)), c = entered(n?.cells.peek(key))
        return { ...keyToAddress(key), ...(w ? { was: shown(old, w) } : {}), ...(c ? { now: shown(now, c) } : {}) }
      })
    })
  }
  return { cells: sheets.reduce((t, s) => t + s.cells, 0), formats: sheets.reduce((t, s) => t + s.formats, 0), sheets, names: changedNames(old, now, follow), more }
}

function changedNames(old: Workbook, now: Workbook, follow?: Follow): string[] {
  const list = (wb: Workbook, to?: Follow) => new Map(wb.names.filter((n) => !n.hidden).map((n) => [`${n.scopeSheetId ? `${wb.getSheet(n.scopeSheetId)?.name}!` : ''}${n.name}`, showLinks(wb.links, to ? to(n.formula) : n.formula)]))
  const a = list(old, follow), b = list(now)
  return [...new Set([...a.keys(), ...b.keys()])].filter((k) => a.get(k) !== b.get(k)).sort().slice(0, 200)
}
