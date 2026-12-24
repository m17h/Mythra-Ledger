/** Turns the values kept of other workbooks into sheets the engine can read, and collects them. */
import { MAX_COLS, MAX_ROWS } from '../model/address'
import { Sheet } from '../model/sheet'
import type { CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { tokenize } from '../engine/tokenizer'
import { sameName, type LinkCells, type LinkName, type LinkSheet, type WorkbookLink } from './model'

const sheets = new WeakMap<LinkCells, Sheet>()

/** The cached values as a sheet of its own (never part of Workbook.sheets). */
export function shadowSheet(cells: LinkCells, id: string, name: string): Sheet {
  let s = sheets.get(cells)
  if (s?.id === id) return s
  s = new Sheet(id, name)
  for (let i = 0; i < cells.values.length; i++) s.cells.set(cells.rows[i] * MAX_COLS + cells.cols[i], { value: cells.values[i], styleId: 0 })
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
export function linkUses(wb: Workbook): LinkUse[] {
  const areas = wb.links.map(() => new Map<string, LinkArea>())
  const names = wb.links.map(() => new Set<string>())
  for (const f of linkFormulas(wb)) {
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
