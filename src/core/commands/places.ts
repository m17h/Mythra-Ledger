/** References typed into dialogs and given by tools: ranges, names, several areas separated by commas. */
import { parseSheetRange, type RangeAddress } from '../model/address'
import type { Workbook } from '../model/workbook'
import { findName, nameRange } from './names'
import type { Sheet } from '../model/sheet'
import { readLinks, sameName, shadowSheet, type WorkbookLink } from '../links'
import { tokenize } from '../engine/tokenizer'

export interface Place {
  sheetId: string
  range: RangeAddress
}

/** Commas outside quoted sheet names. */
const areas = (text: string): string[] => text.match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? []

/** The areas a text stands for, or null when it is not a reference. References without a sheet mean `sheetId`. */
export function parsePlaces(wb: Workbook, sheetId: string, text: string): Place[] | null {
  const out: Place[] = []
  for (const part of areas(text.trim().replace(/^=/, ''))) {
    const t = part.trim()
    const name = findName(wb, t, sheetId), at = name && nameRange(wb, name)
    if (at) { out.push(at); continue }
    const table = wb.sheets.flatMap((s) => s.props.tables.map((x) => ({ s, x }))).find(({ x }) => x.name.toLowerCase() === t.toLowerCase())
    if (table) { const { x } = table; out.push({ sheetId: table.s.id, range: { start: { row: x.range.start.row + (x.headerRow ? 1 : 0), col: x.range.start.col }, end: { row: x.range.end.row - (x.totalsRow ? 1 : 0), col: x.range.end.col } } }); continue }
    const p = parseSheetRange(t.replace(/\$/g, ''))
    const sheet = p && (p.sheet ? wb.getSheetByName(p.sheet) : wb.getSheet(sheetId))
    if (!p || !sheet) return null
    out.push({ sheetId: sheet.id, range: p.range })
  }
  return out.length ? out : null
}

/** Areas of other workbooks, as `linkedPlaces` finds them, in the values read of those workbooks. */
export function bookPlaces(wb: Workbook, text: string, books: WorkbookLink[]): (Place & { sheet: Sheet; prefix: string })[] | null {
  if (!books.length) return null
  const out: (Place & { sheet: Sheet; prefix: string })[] = []
  for (const { link, sheet, range } of linkedPlaces(wb, text, books).places) {
    const i = books[link]?.sheets.findIndex((s) => sameName(s.name, sheet)) ?? -1, cells = books[link]?.sheets[i]?.cells
    if (!cells) return null
    const s = shadowSheet(cells, `book${link + 1}_${i}`, `[${link + 1}]${books[link].sheets[i].name}`)
    out.push({ sheetId: s.id, sheet: s, range, prefix: `'${s.name.replace(/'/g, "''")}'!` })
  }
  return out.length ? out : null
}

/** What a typed reference names in other workbooks. `links`: those known, with new ones added. Names need the names of the book. */
export function linkedPlaces(wb: Workbook, text: string, known: readonly WorkbookLink[] = []): { links: readonly WorkbookLink[]; places: { link: number; sheet: string; range: RangeAddress }[]; names: { link: number; name: string }[] } {
  const places: { link: number; sheet: string; range: RangeAddress }[] = [], names: { link: number; name: string }[] = []
  const r = readLinks(known, text.trim().replace(/^=/, ''), (name) => !!wb.getSheetByName(name), wb.folder)
  const take = (link: number, sheet: string, t: { r1: number; c1: number; r2: number; c2: number }) => places.push({ link, sheet, range: { start: { row: t.r1, col: t.c1 }, end: { row: t.r2, col: t.c2 } } })
  for (const t of tokenize(r.formula)) {
    const m = /^\[(\d+)\](.*)$/s.exec(t.ref?.sheet ?? t.sheet ?? ''), link = m ? Number(m[1]) - 1 : -1
    if (!m) continue
    if (t.ref && t.ref.kind !== 'error') take(link, m[2], t.ref)
    else if (t.type === 'name') {
      const name = t.text.slice(t.text.lastIndexOf('!') + 1), refersTo = r.links[link]?.names.find((n) => sameName(n.name, name))?.refersTo
      names.push({ link, name })
      const ref = refersTo && tokenize(refersTo).find((x) => x.ref?.sheet && x.ref.kind !== 'error')?.ref
      if (ref) take(link, ref.sheet!, ref)
    }
  }
  return { links: r.links, places, names }
}

/** One area, or an error naming what was typed. */
export function onePlace(wb: Workbook, sheetId: string, text: string, what = 'Reference'): Place {
  const p = parsePlaces(wb, sheetId, text)
  if (!p || p.length !== 1) throw new Error(text.trim() ? `"${text.trim()}" is not a valid reference.` : `${what}: type a reference.`)
  return p[0]
}
