/** Turns the values kept of other workbooks into sheets the engine can read, and collects them. */
import { MAX_COLS, MAX_ROWS } from '../model/address'
import { Sheet } from '../model/sheet'
import type { CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { tokenize } from '../engine/tokenizer'
import { sameName, type LinkCells, type LinkName, type LinkSheet, type WorkbookLink } from './model'

const sheets = new WeakMap<LinkCells, Sheet>()
/** Asked areas bigger than this stay blank rather than #REF!. */
const MAX_ASKED = 10_000

/** The cached values as a sheet of its own (never part of Workbook.sheets). */
export function shadowSheet(cells: LinkCells, id: string, name: string, asked?: string[]): Sheet {
  let s = sheets.get(cells)
  if (s?.id === id && !asked) return s
  s = new Sheet(id, name)
  for (let i = 0; i < cells.values.length; i++) s.cells.set(cells.rows[i] * MAX_COLS + cells.cols[i], { value: cells.values[i], styleId: 0 })
  if (asked) {
    let left = MAX_ASKED
    for (const key of asked) {
      const [r1, c1, r2, c2] = key.split(',').map(Number)
      if ((left -= (r2 - r1 + 1) * (c2 - c1 + 1)) < 0) break
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (!s.cells.has(r * MAX_COLS + c)) s.cells.set(r * MAX_COLS + c, { value: { type: 'error', code: '#REF!' }, styleId: 0 })
    }
    return s
  }
  sheets.set(cells, s)
  return s
}

export interface LinkArea { sheet: string; sheet2?: string; r1: number; c1: number; r2: number; c2: number }
export interface LinkUse { areas: LinkArea[]; names: string[] }

/** Everything that can hold a formula with a link: cells and names (as Excel, which refuses the other places). */
export function* linkFormulas(wb: Workbook): Generator<string> {
  for (const s of wb.sheets) for (const c of s.cells.values()) if (c.formula !== undefined && c.formula.includes("'[")) yield c.formula
  for (const n of wb.names) if (n.formula.includes("'[")) yield n.formula
}

/** What this workbook reads from each link, by link number - 1. */
export const linkUses = (wb: Workbook): LinkUse[] => usesOf(wb, linkFormulas(wb))

function usesOf(wb: Workbook, formulas: Iterable<string>): LinkUse[] {
  const areas = wb.links.map(() => new Map<string, LinkArea>())
  const names = wb.links.map(() => new Set<string>())
  for (const f of formulas) {
    for (const t of tokenize(f)) {
      const m = /^\[(\d+)\](.*)$/s.exec(t.ref?.sheet ?? t.sheet ?? '')
      const i = m ? Number(m[1]) - 1 : -1
      if (!areas[i]) continue
      if (t.type === 'name') names[i].add(m![2] ? `${m![2]}!${t.text.slice(t.text.lastIndexOf('!') + 1)}` : t.text.slice(t.text.lastIndexOf('!') + 1))
      else if (t.ref && t.ref.kind !== 'error') {
        const { r1, c1, r2, c2, sheet2 } = t.ref
        areas[i].set(`${m![2]}|${sheet2 ?? ''}|${r1},${c1},${r2},${c2}`, { sheet: m![2], ...(sheet2 ? { sheet2 } : {}), r1, c1, r2, c2 })
      }
    }
  }
  return areas.map((a, i) => ({ areas: [...a.values()], names: [...names[i]] }))
}

const areaKey = (a: LinkArea): string => `${a.r1},${a.c1},${a.r2},${a.c2}`

/**
 * Formulas were entered in these cells. Where they refer to cells of a linked workbook that were
 * never read (its other values were), the links with those areas marked; null when there are none.
 */
export function askedLinks(wb: Workbook, changed: Map<string, Set<number>>, names = false): WorkbookLink[] | null {
  const mine: string[] = names ? wb.names.map((n) => n.formula).filter((f) => f.includes("'[")) : []
  for (const [id, keys] of changed) {
    const cells = wb.getSheet(id)?.cells
    if (cells) for (const k of keys) { const f = cells.peek(k)?.formula; if (f !== undefined && f.includes("'[")) mine.push(f) }
  }
  if (!mine.length) return null
  const found: { link: number; sheet: number; area: LinkArea }[] = []
  usesOf(wb, new Set(mine)).forEach((use, i) => {
    const l = wb.links[i]
    const areas = [...use.areas]
    for (const n of use.names) {
      const at = n.lastIndexOf('!'), hit = l.names.find((x) => sameName(x.name, n.slice(at + 1)))
      if (hit?.refersTo) for (const t of tokenize(hit.refersTo)) if (t.ref?.sheet && t.ref.kind !== 'error') areas.push({ sheet: t.ref.sheet, r1: t.ref.r1, c1: t.ref.c1, r2: t.ref.r2, c2: t.ref.c2 })
    }
    for (const a of areas) {
      const sheet = l.sheets.findIndex((s) => sameName(s.name, a.sheet)), cells = l.sheets[sheet]?.cells
      if (!cells || l.sheets[sheet].missing || (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1) > MAX_ASKED) continue
      const s = shadowSheet(cells, `ext${i + 1}_${sheet}`, `[${i + 1}]${l.sheets[sheet].name}`)
      let all = true
      for (let r = a.r1; r <= a.r2 && all; r++) for (let c = a.c1; c <= a.c2 && all; c++) all = s.cells.has(r * MAX_COLS + c)
      if (!all) found.push({ link: i, sheet, area: a })
    }
  })
  if (!found.length) return null
  // Blank in the other workbook: other formulas read those cells before.
  const known = usesOutside(wb, changed, names)
  const asked = found.filter(({ link, area: a }) => !known[link].areas.some((b) => sameName(a.sheet, b.sheet) && b.r1 <= a.r1 && b.c1 <= a.c1 && b.r2 >= a.r2 && b.c2 >= a.c2))
  if (!asked.length) return null
  return wb.links.map((l, i) => {
    const own = asked.filter((x) => x.link === i)
    if (!own.length) return l
    return { ...l, sheets: l.sheets.map((s, j) => { const more = own.filter((x) => x.sheet === j).map((x) => areaKey(x.area)); return more.length ? { ...s, asked: [...new Set([...(s.asked ?? []), ...more])] } : s }) }
  })
}

/** What the formulas outside `without` read. */
function usesOutside(wb: Workbook, without: Map<string, Set<number>>, names: boolean): LinkUse[] {
  const list = new Set<string>()
  for (const s of wb.sheets) { const not = without.get(s.id); for (const [k, c] of s.cells) if (c.formula !== undefined && c.formula.includes("'[") && !not?.has(k)) list.add(c.formula) }
  if (!names) for (const n of wb.names) if (n.formula.includes("'[")) list.add(n.formula)
  return usesOf(wb, list)
}

/** No more than this many values are kept of one link. */
export const MAX_LINK_CELLS = 2_000_000

/**
 * The part of `book` (the other workbook, opened) that `use` asks for. Sheet names not found are
 * marked; names of the book are kept with what they refer to.
 */
export function collectLink(book: Workbook, use: LinkUse, path: string): WorkbookLink {
  const wanted = new Map<string, LinkArea[]>()
  const add = (sheet: string, a: LinkArea) => { const k = sheet.toLowerCase(); wanted.set(k, [...(wanted.get(k) ?? []), a]) }
  const place = (a: LinkArea) => {
    if (!a.sheet2) return add(a.sheet, a)
    const i = book.sheets.findIndex((s) => sameName(s.name, a.sheet)), j = book.sheets.findIndex((s) => sameName(s.name, a.sheet2!))
    if (i >= 0 && j >= 0) for (const s of book.sheets.slice(Math.min(i, j), Math.max(i, j) + 1)) add(s.name, a)
  }
  use.areas.forEach(place)
  const names: LinkName[] = book.names.filter((n) => !n.hidden).map((n) => ({ name: n.name, refersTo: n.formula.replace(/^=/, ''), ...(n.scopeSheetId ? { sheet: book.getSheet(n.scopeSheetId)?.name } : {}) }))
  const seen = new Set<string>()
  const follow = (name: string, sheet?: string) => {
    const key = `${sheet ?? ''}!${name}`.toLowerCase()
    if (seen.has(key)) return
    seen.add(key)
    const n = names.find((x) => sameName(x.name, name) && sheet !== undefined && x.sheet !== undefined && sameName(x.sheet, sheet)) ?? names.find((x) => sameName(x.name, name) && x.sheet === undefined)
    if (n?.refersTo) for (const t of tokenize(n.refersTo)) {
      if (t.ref?.sheet && t.ref.kind !== 'error') place({ sheet: t.ref.sheet, ...(t.ref.sheet2 ? { sheet2: t.ref.sheet2 } : {}), r1: t.ref.r1, c1: t.ref.c1, r2: t.ref.r2, c2: t.ref.c2 })
      else if (t.type === 'name') follow(t.text.slice(t.text.lastIndexOf('!') + 1), n.sheet)
    }
  }
  for (const n of use.names) { const at = n.lastIndexOf('!'); follow(n.slice(at + 1), at < 0 ? undefined : n.slice(0, at)) }
  let count = 0
  const out: LinkSheet[] = book.sheets.map((s) => {
    const list = wanted.get(s.name.toLowerCase())
    wanted.delete(s.name.toLowerCase())
    if (!list) return { name: s.name }
    const found = new Map<number, CellValue>()
    const whole = list.some((a) => a.r1 === 0 && a.c1 === 0 && a.r2 >= MAX_ROWS - 1 && a.c2 >= MAX_COLS - 1)
    const size = list.reduce((n, a) => n + (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1), 0)
    if (whole || size > s.cells.size) {
      for (const [k, c] of s.cells) {
        const r = Math.floor(k / MAX_COLS), col = k - r * MAX_COLS
        if (c.value !== null && list.some((a) => r >= a.r1 && r <= a.r2 && col >= a.c1 && col <= a.c2)) found.set(k, c.value)
      }
    } else for (const a of list) for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) {
      const v = s.cells.peek(r * MAX_COLS + c)?.value
      if (v !== undefined && v !== null) found.set(r * MAX_COLS + c, v)
    }
    if ((count += found.size) > MAX_LINK_CELLS) throw new Error('The formulas refer to too many cells of the other workbook. Refer to a smaller range.')
    const keys = [...found.keys()].sort((x, y) => x - y)
    return { name: s.name, cells: { rows: keys.map((k) => Math.floor(k / MAX_COLS)), cols: keys.map((k) => k % MAX_COLS), values: keys.map((k) => found.get(k)!) } }
  })
  for (const [, list] of wanted) out.push({ name: list[0].sheet, missing: true, cells: { rows: [], cols: [], values: [] } })
  return { path, sheets: out, names }
}
