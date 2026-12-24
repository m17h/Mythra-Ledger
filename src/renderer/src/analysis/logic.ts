/** Pure helpers for the analysis UI (unit-tested without a DOM). */
import { type FunctionInfo } from '@core/engine'
import { numberText } from '@core/engine/values'
import { region } from '@core/locale/region'
import type { CellValue } from '@core/model/types'
import type { PivotAxisField, PivotDef, PivotFilterField, PivotShowAs, PivotValueField } from '@core/pivot/types'
import { tokenize } from '../formula/tokens'

export type Area = 'filters' | 'cols' | 'rows' | 'values'

/** Show Values As: mode, name, and what it is compared with (a field, or a field and an item). */
export const SHOW_AS: [PivotShowAs, string, ('field' | 'item')?][] = [
  ['normal', 'No Calculation'],
  ['percentOfGrandTotal', '% of Grand Total'],
  ['percentOfColumnTotal', '% of Column Total'],
  ['percentOfRowTotal', '% of Row Total'],
  ['percentOf', '% Of', 'item'],
  ['percentOfParentRowTotal', '% of Parent Row Total'],
  ['percentOfParentColumnTotal', '% of Parent Column Total'],
  ['percentOfParentTotal', '% of Parent Total', 'field'],
  ['difference', 'Difference From', 'item'],
  ['percentDifference', '% Difference From', 'item'],
  ['runningTotal', 'Running Total In', 'field'],
  ['percentRunningTotal', '% Running Total In', 'field'],
  ['rankAscending', 'Rank Smallest to Largest', 'field'],
  ['rankDescending', 'Rank Largest to Smallest', 'field'],
  ['index', 'Index']
]

/** Sorts and filters point at value fields by position: keep them right when `values` changes. */
export function keepValueRefs(p: PivotDef, patch: Partial<PivotDef>): Partial<PivotDef> {
  if (!patch.values) return patch
  const next = patch.values
  const at = p.values.map((v, i) => {
    const same = next.indexOf(v)
    return same >= 0 ? same : next.length === p.values.length && !p.values.includes(next[i]) ? i : -1
  })
  if (at.every((n, i) => n === i)) return patch
  const fix = (f: PivotAxisField): PivotAxisField => {
    const { sortByValue: s, valueFilter: v } = f
    if (!s && !v) return f
    const out = { ...f }
    if (s) { if (at[s.value] >= 0) out.sortByValue = { ...s, value: at[s.value] }; else delete out.sortByValue }
    if (v) { if (at[v.by] >= 0) out.valueFilter = { ...v, by: at[v.by] }; else delete out.valueFilter }
    return out
  }
  return { ...patch, rows: (patch.rows ?? p.rows).map(fix), cols: (patch.cols ?? p.cols).map(fix) }
}

/** Search like Excel's "Search for a function": names first, then words in descriptions. */
export function searchFunctions(all: FunctionInfo[], q: string): FunctionInfo[] {
  const query = q.trim().toLowerCase()
  if (!query) return all
  const words = query.split(/\s+/).filter((w) => w.length > 1 || query.length === 1)
  const score = (f: FunctionInfo) => {
    const n = f.name.toLowerCase()
    if (n === query) return 100
    if (n.startsWith(query)) return 80
    if (n.includes(query)) return 60
    const d = f.description.toLowerCase()
    const hits = words.filter((w) => d.includes(w) || n.includes(w)).length
    return hits ? 10 + (hits / words.length) * 30 : 0
  }
  return all.map((f) => ({ f, s: score(f) })).filter((x) => x.s > 0).sort((a, b) => b.s - a.s || a.f.name.localeCompare(b.f.name)).map((x) => x.f)
}

/** The innermost function call around `caret` in formula text (with "="), with its argument texts. */
export function callAtCaret(text: string, caret: number): { name: string; start: number; end: number; args: string[] } | null {
  const toks = tokenize(text)
  const stack: { name: string | null; start: number; open: number; seps: number[] }[] = []
  const calls: { name: string; start: number; open: number; close: number; seps: number[] }[] = []
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.type === 'open') {
      const prev = toks[i - 1]
      stack.push({ name: prev?.type === 'func' ? prev.text : null, start: prev?.type === 'func' ? prev.start : t.start, open: t.end, seps: [] })
    } else if (t.type === 'sep') stack[stack.length - 1]?.seps.push(t.start)
    else if (t.type === 'close') {
      const s = stack.pop()
      if (s?.name) calls.push({ name: s.name, start: s.start, open: s.open, close: t.start, seps: s.seps })
    }
  }
  for (const s of stack) if (s.name) calls.push({ name: s.name, start: s.start, open: s.open, close: text.length, seps: s.seps })
  const around = calls.filter((c) => caret >= c.start && caret <= c.close + 1).sort((a, b) => b.start - a.start)
  const c = around[0]
  if (!c) return null
  const bounds = [c.open, ...c.seps.map((p) => p + 1)]
  const ends = [...c.seps, c.close]
  const args = bounds.map((b, i) => text.slice(b, ends[i]).trim())
  const end = c.close < text.length ? c.close + 1 : text.length
  return { name: c.name.toUpperCase().replace(/^_XLFN\./, ''), start: c.start, end, args: args.length === 1 && args[0] === '' ? [] : args }
}

/** "= value" text for an argument or the result (Excel shows arrays as {a,b;c,d}). */
export function previewText(v: CellValue | CellValue[][] | undefined): string {
  if (v === undefined) return ''
  const one = (x: CellValue): string => {
    if (x === null) return '0'
    // Like Excel's argument previews: at most 10 significant digits.
    if (typeof x === 'number') return numberText(Number.isFinite(x) && x !== 0 ? Number(x.toPrecision(10)) : x, region())
    if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE'
    if (typeof x === 'string') return `"${x}"`
    return x.code
  }
  if (Array.isArray(v)) {
    const rows = v.slice(0, 20).map((r) => r.slice(0, 20).map(one).join(region().arrayColumn))
    const s = '{' + rows.join(';') + (v.length > 20 ? ';…' : '') + '}'
    return s.length > 80 ? s.slice(0, 78) + '…}' : s
  }
  return one(v)
}

/** The chip that stands for the value fields as a group (as Excel names it). */
export const VALUES_CHIP = 'Σ Values'
/** Position of the Values chip among the fields of `area`; -1 = not there. */
export function valuesChipAt(p: Pick<PivotDef, 'values' | 'rows' | 'cols' | 'valuesOn' | 'valuesAt'>, area: Area): number {
  if (p.values.length < 2 || (p.valuesOn ?? 'cols') !== area) return -1
  return Math.min(p[area as 'rows'].length, Math.max(0, p.valuesAt ?? Infinity))
}

/** Move a field, or the Values chip, to place `at` of an area; places count the chip too. */
export function placeChip(p: PivotDef, field: string, to: Area, at: number, from: Area | null, fromIndex: number, agg?: PivotValueField['agg']): Partial<PivotDef> | null {
  if (field === VALUES_CHIP) {
    if (to !== 'rows' && to !== 'cols') return null
    const now = valuesChipAt(p, to)
    return { valuesOn: to, valuesAt: now >= 0 && now < at ? at - 1 : at }
  }
  const chip = valuesChipAt(p, to)
  const patch = placeField(p, field, to, chip >= 0 && at > chip ? at - 1 : at, from, fromIndex, agg)
  // Fields put in or taken out before the chip move it along; at the end it stays at the end.
  const area = p.valuesOn ?? 'cols'
  const was = valuesChipAt(p, area)
  if (was < 0 || (p.valuesAt === undefined && !(to === area && at <= was))) return patch
  const before = p[area].slice(0, was).filter((f) => patch[area]!.includes(f) && f.field.toLowerCase() !== field.toLowerCase()).length
  return { ...patch, valuesAt: before + (to === area && at <= was ? 1 : 0) }
}

/** Pure helpers (exported for tests): move/add/remove fields between areas. */
export function removeFrom(p: PivotDef, area: Area, index: number): Partial<PivotDef> {
  const list = [...(p[area] as unknown[])]
  list.splice(index, 1)
  return { [area]: list } as Partial<PivotDef>
}

export function placeField(p: PivotDef, field: string, to: Area, at: number, from: Area | null, fromIndex: number, agg?: PivotValueField['agg']): Partial<PivotDef> {
  const next: Pick<PivotDef, Area> = { filters: [...p.filters], cols: [...p.cols], rows: [...p.rows], values: [...p.values] }
  let moved: PivotAxisField | PivotFilterField | PivotValueField | undefined
  if (from) {
    moved = next[from][fromIndex]
    ;(next[from] as unknown[]).splice(fromIndex, 1)
    if (from === to && fromIndex < at) at--
  }
  const insert = <T,>(list: T[], item: T) => list.splice(Math.max(0, Math.min(at, list.length)), 0, item)
  if (to === 'values') {
    const v: PivotValueField = from === 'values' && moved ? (moved as PivotValueField) : { field, agg: agg ?? 'sum' }
    insert(next.values, v)
  } else {
    // A field lives in only one of Filters / Columns / Rows.
    for (const a of ['filters', 'cols', 'rows'] as const) next[a] = (next[a] as { field: string }[]).filter((f) => f.field.toLowerCase() !== field.toLowerCase()) as never
    const base = moved && from !== 'values' ? moved : undefined
    if (to === 'filters') insert(next.filters, { field, ...(base && 'selected' in base ? { selected: (base as PivotFilterField).selected } : {}) })
    else insert(next[to], { field, ...(base && from !== 'filters' ? (base as PivotAxisField) : {}) } as PivotAxisField)
  }
  return next
}


/**
 * Keyboard movement in a single-select list box (Insert Function's function list): the new
 * index for `key`, or null when the key is not a list navigation key. Printable characters jump
 * to the next item starting with that letter (wrapping), like Excel's list boxes.
 */
export function listNavIndex(key: string, index: number, labels: readonly string[], page = 8): number | null {
  const n = labels.length
  if (!n) return null
  const at = index < 0 ? -1 : Math.min(index, n - 1)
  switch (key) {
    case 'ArrowDown':
      return Math.min(n - 1, at + 1)
    case 'ArrowUp':
      return Math.max(0, at - 1)
    case 'Home':
      return 0
    case 'End':
      return n - 1
    case 'PageDown':
      return Math.min(n - 1, Math.max(0, at) + page)
    case 'PageUp':
      return Math.max(0, at - page)
  }
  if (key.length !== 1 || !/\S/.test(key)) return null
  const ch = key.toLowerCase()
  for (let k = 1; k <= n; k++) {
    const i = (at + k + n) % n
    if (labels[i].toLowerCase().startsWith(ch)) return i
  }
  return null
}
