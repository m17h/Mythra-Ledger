/**
 * What table and PivotTable styles contribute to cells on the grid and in print. The table's look sits UNDER the
 * cell's own formatting; conditional formats go on top of both.
 */
import { cellKey, rangesIntersect, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { AutoFilter, CellStyle, TableDef } from '@core/model/types'
import { hasCriterion } from '@core/commands/filterCriteria'
import { mergeStyle } from '@core/model/styles'
import { firstDataRow, lastDataRow, showsFilterButtons, tableAt } from '@core/model/tables'
import { tableCellStyle, tableStyle, type CustomTableStyles, type TableCellStyle, type TableStyleDef } from '@core/model/tableStyles'
import { isModern } from '@core/pivot/getPivotData'
import { pivotCellStyle, pivotStyle } from '@core/pivot/styles'
import type { ThemeColors } from '@core/model/theme'
import type { FilterButtons } from './render'

/** The table style of a cell as a CellStyle, or null outside styled tables. */
export type TableLook = (row: number, col: number) => CellStyle | null

const BLACK = '#000000'

function toCellStyle(s: TableCellStyle): CellStyle {
  // Automatic (black) ink on an unfilled cell follows the grid's text colour, so it stays readable in dark mode.
  const auto = (c: string | undefined) => (!s.fill && c === BLACK ? undefined : c)
  const out: CellStyle = {}
  if (s.fill) out.fill = { color: s.fill }
  const color = auto(s.color)
  if (color || s.bold || s.italic || s.underline || s.strike) out.font = { ...(color ? { color } : {}), ...(s.bold ? { bold: true } : {}), ...(s.italic ? { italic: true } : {}), ...(s.underline ? { underline: s.underline } : {}), ...(s.strike ? { strike: true } : {}) }
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const e = s[side]
    if (!e) continue
    const c = auto(e.color)
    ;(out.border ??= {})[side] = { style: e.style, ...(c ? { color: c } : {}) }
  }
  return out
}

const hiddenCache = new WeakMap<object, Map<string, number[]>>()
/** Hidden rows among a table's data rows, sorted. `owner` = an object replaced whenever rows are hidden or shown. */
function hiddenIn(sheet: Sheet, t: TableDef, owner: object): number[] {
  let m = hiddenCache.get(owner)
  if (!m) hiddenCache.set(owner, (m = new Map()))
  const a = firstDataRow(t), b = lastDataRow(t)
  const key = `${a}:${b}`
  let list = m.get(key)
  if (!list) {
    list = []
    for (const [from, to] of sheet.hiddenRows.spans(a, b)) for (let r = from; r <= to; r++) list.push(r)
    m.set(key, list)
  }
  return list
}
function countBelow(sorted: number[], row: number): number {
  let lo = 0, hi = sorted.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (sorted[mid] < row) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** Null when no styled table or PivotTable touches `window` (the usual case: nothing to pay). */
export function tableLook(sheet: Sheet, window: RangeAddress, owner: object, colors?: ThemeColors, custom?: CustomTableStyles): TableLook | null {
  const near = { start: { row: window.start.row - 1, col: window.start.col - 1 }, end: { row: window.end.row + 1, col: window.end.col + 1 } }
  const list: { t: TableDef; def: TableStyleDef; hidden: number[]; first: number }[] = []
  for (const t of sheet.props.tables) {
    if (!t.styleName || !rangesIntersect(t.range, near)) continue
    const def = tableStyle(t.styleName, colors, custom)
    if (def) list.push({ t, def, hidden: t.showBandedRows ? hiddenIn(sheet, t, owner) : [], first: firstDataRow(t) })
  }
  const pivots = (sheet.props.pivots ?? []).flatMap((p) => {
    const els = p.output && p.report && isModern(p) && rangesIntersect(p.output, near) ? pivotStyle(p.style, colors, custom) : undefined
    return els ? [{ p, els }] : []
  })
  if (!list.length && !pivots.length) return null
  const memo = new Map<number, CellStyle | null>()
  return (row, col) => {
    const k = cellKey(row, col)
    let s = memo.get(k)
    if (s !== undefined) return s
    s = null
    for (const x of list) {
      const st = tableCellStyle(x.def, x.t, row, col, row - x.first - (x.hidden.length ? countBelow(x.hidden, row) : 0))
      if (st) { s = toCellStyle(st); break }
    }
    if (!s) for (const { p, els } of pivots) {
      const st = pivotCellStyle(els, p, row, col)
      // Fills are chosen for black ink, also where the style names no colour.
      if (st) { s = toCellStyle(st.fill && !st.color ? { ...st, color: BLACK } : st); break }
    }
    memo.set(k, s)
    return s
  }
}

/** The cell's own formatting over the table's. Black text is Excel's default ink, so the table's colour wins over it. */
export function overTable(look: CellStyle | null, own: CellStyle): CellStyle {
  if (!look) return own
  const out = mergeStyle(look, own)
  if (look.font?.color && own.font?.color?.toLowerCase() === BLACK) out.font = { ...out.font, color: look.font.color }
  if (look.fill && own.fill && !own.fill.color) out.fill = look.fill
  return out
}

/** Every row of filter buttons on the sheet: its own AutoFilter's and one per table that shows them. */
export function sheetFilterButtons(sheet: Pick<Sheet, 'props'>): (FilterButtons & { tableId?: string })[] {
  const out: (FilterButtons & { tableId?: string })[] = []
  const active = (columns: AutoFilter['columns'], c0: number) => new Set(Object.entries(columns).filter(([, f]) => hasCriterion(f)).map(([k]) => +k + c0))
  const af = sheet.props.autoFilter
  if (af) out.push({ row: af.range.start.row, first: af.range.start.col, last: af.range.end.col, filtered: active(af.columns, 0), sorted: sorts(af.sort, 0) })
  for (const t of sheet.props.tables) {
    if (!showsFilterButtons(t)) continue
    const c0 = t.range.start.col
    out.push({ tableId: t.id, row: t.range.start.row, first: c0, last: t.range.end.col, filtered: active(t.filter?.columns ?? {}, c0), sorted: sorts(t.filter?.sort, c0) })
  }
  return out
}
const sorts = (keys: { col: number; descending?: boolean }[] | undefined, c0: number) => new Map((keys ?? []).map((k) => [k.col + c0, !!k.descending]))

/** Is Data > Filter on for this cell: its table's buttons, or outside tables the sheet's own filter. */
export function filterButtonsOn(sheet: Pick<Sheet, 'props'>, at: { row: number; col: number }): boolean {
  const t = tableAt(sheet, at.row, at.col)
  return t ? showsFilterButtons(t) : !!sheet.props.autoFilter
}

/** The filter button row a cell belongs to. */
export const filterButtonsAt = (sheet: Pick<Sheet, 'props'>, row: number, col: number): (FilterButtons & { tableId?: string }) | undefined =>
  sheetFilterButtons(sheet).find((b) => b.row === row && col >= b.first && col <= b.last)
