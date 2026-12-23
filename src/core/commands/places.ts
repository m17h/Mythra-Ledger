/** References typed into dialogs and given by tools: ranges, names, several areas separated by commas. */
import { parseSheetRange, type RangeAddress } from '../model/address'
import type { Workbook } from '../model/workbook'
import { findName, nameRange } from './names'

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

/** One area, or an error naming what was typed. */
export function onePlace(wb: Workbook, sheetId: string, text: string, what = 'Reference'): Place {
  const p = parsePlaces(wb, sheetId, text)
  if (!p || p.length !== 1) throw new Error(text.trim() ? `"${text.trim()}" is not a valid reference.` : `${what}: type a reference.`)
  return p[0]
}
