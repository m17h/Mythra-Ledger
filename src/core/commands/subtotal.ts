/** Data > Subtotal: subtotal rows at each change in a column, a grand total, and the outline over them. */
import { cellKey, formatRange as rangeText, rangesIntersect, type RangeAddress } from '../model/address'
import { outlineLevels } from '../model/outline'
import type { CellValue } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { formatCellValue } from '../format'
import { userRegion } from '../locale/region'
import { deleteRows, insertCols, insertRows, type CmdOpts } from './index'
import { setOutlineLevels } from './outline'

export const SUBTOTAL_FUNCTIONS: { id: string; label: string; code: number; word: string }[] = [
  { id: 'sum', label: 'Sum', code: 9, word: 'Total' },
  { id: 'count', label: 'Count', code: 3, word: 'Count' },
  { id: 'average', label: 'Average', code: 1, word: 'Average' },
  { id: 'max', label: 'Max', code: 4, word: 'Max' },
  { id: 'min', label: 'Min', code: 5, word: 'Min' },
  { id: 'product', label: 'Product', code: 6, word: 'Product' },
  { id: 'countNums', label: 'Count Numbers', code: 2, word: 'Count' },
  { id: 'stdDev', label: 'StdDev', code: 7, word: 'StdDev' },
  { id: 'stdDevp', label: 'StdDevp', code: 8, word: 'StdDevp' },
  { id: 'var', label: 'Var', code: 10, word: 'Var' },
  { id: 'varp', label: 'Varp', code: 11, word: 'Varp' }
]

export interface SubtotalOptions {
  /** Sheet column whose changes make the groups. */
  groupBy: number
  /** One of SUBTOTAL_FUNCTIONS' ids. */
  fn: string
  /** Sheet columns to total. */
  columns: number[]
  /** Remove the subtotals that are there first. Default true. */
  replace?: boolean
  pageBreaks?: boolean
  /** Subtotals below their group (default) or above. */
  summaryBelow?: boolean
}

const isSubtotalRow = (sheet: Sheet, r: RangeAddress, row: number) => {
  for (let c = r.start.col; c <= r.end.col; c++) if (/^\s*SUBTOTAL\(/i.test(sheet.cells.peek(cellKey(row, c))?.formula ?? '')) return true
  return false
}

const GRAND = new RegExp(`^Grand (${[...new Set(SUBTOTAL_FUNCTIONS.map((f) => f.word))].join('|')})$`)

const isGrand = (sheet: Sheet, r: RangeAddress, row: number) => {
  for (let c = r.start.col; c <= r.end.col; c++) {
    const v = sheet.getValue(row, c)
    if (typeof v === 'string' && GRAND.test(v)) return true
  }
  return false
}

const same = (a: CellValue, b: CellValue) => (typeof a === 'string' && typeof b === 'string' ? a.toLowerCase() === b.toLowerCase() : JSON.stringify(a) === JSON.stringify(b))

function check(sheet: Sheet, range: RangeAddress): void {
  if (sheet.props.tables.some((t) => rangesIntersect(t.range, range))) throw new Error('Subtotals cannot be added to a table. Convert the table to a range first (Table Design > Convert to Range).')
  if (range.end.row <= range.start.row) throw new Error('Select a list with a header row and at least one row of data.')
}

/**
 * Add subtotals to a list (`range` includes its header row). Rows are inserted in the whole sheet, like
 * in Excel. When the grouping column is itself totalled, a label column is added on the left.
 */
export function addSubtotals(wb: Workbook, sheetId: string, range: RangeAddress, options: SubtotalOptions, opts?: CmdOpts): RangeAddress {
  const sheet = wb.getSheet(sheetId)!
  const f = SUBTOTAL_FUNCTIONS.find((x) => x.id === options.fn)
  if (!f) throw new Error(`Unknown subtotal function "${options.fn}".`)
  if (!options.columns.length) throw new Error('Choose at least one column to add subtotals to.')
  if ([options.groupBy, ...options.columns].some((c) => c < range.start.col || c > range.end.col)) throw new Error('The subtotal columns must be inside the list.')
  check(sheet, range)
  let area = range
  wb.transact(opts?.label ?? 'Subtotal', () => {
    if (options.replace !== false) area = removeSubtotals(wb, sheetId, area) ?? area
    if (area.end.row <= area.start.row) throw new Error('Select a list with a header row and at least one row of data.')
    const below = options.summaryBelow !== false
    let { groupBy, columns } = options
    let labelCol = groupBy
    if (columns.includes(groupBy)) {
      const c = area.start.col
      const free = sheet.getValue(area.start.row, c) === null && !columns.includes(c) && c !== groupBy
      if (!free) {
        insertCols(wb, sheetId, c, 1)
        groupBy++
        columns = columns.map((x) => x + 1)
        area = { start: area.start, end: { ...area.end, col: area.end.col + 1 } }
      }
      labelCol = c
    }
    const first = area.start.row + 1
    const last = area.end.row
    const old = outlineLevels(sheet.props.rowGroups)
    interface Item { src: number; level: number; label?: string; from?: number; to?: number; sub?: boolean }
    // Groups: runs of data rows with one key; subtotal rows already there separate runs.
    const groups: { a: number; b: number; key: CellValue; row: number }[] = []
    for (let r = first; r <= last; r++) {
      if (isSubtotalRow(sheet, area, r)) continue
      const key = sheet.getValue(r, groupBy)
      const g = groups[groups.length - 1]
      if (g && g.b === r - 1 && same(g.key, key)) g.b = r
      else groups.push({ a: r, b: r, key, row: r })
    }
    if (!groups.length) throw new Error('There is no data to total.')
    const text = (g: { key: CellValue; row: number }) => formatCellValue(g.key, wb.styles.get(sheet.styleIdAt(g.row, groupBy)).numberFormat, userRegion()).text
    const grandLabel = `Grand ${f.word}`
    let hasGrand = false
    for (let r = first; r <= last; r++) if (isSubtotalRow(sheet, area, r) && sheet.getValue(r, labelCol) === grandLabel) hasGrand = true
    const anyGrand = [...Array(last - first + 1).keys()].some((i) => isSubtotalRow(sheet, area, first + i) && isGrand(sheet, area, first + i))
    // The rows as they will be, in order.
    const items: Item[] = []
    const startsAt = new Map(groups.map((g) => [g.a, g]))
    const endsAt = new Map(groups.map((g) => [g.b, g]))
    let deep = false
    for (let r = first; r <= last; r++) {
      const base = old.get(r) ?? 0
      const isSub = isSubtotalRow(sheet, area, r)
      const grandRow = isSub && isGrand(sheet, area, r)
      const extra = anyGrand || grandRow ? 0 : 1
      const s = startsAt.get(r)
      if (!below && s) items.push({ src: -1, level: base + extra, label: `${text(s)} ${f.word}`, from: s.a, to: s.b })
      items.push({ src: r, level: base + extra + (isSub ? 0 : 1), sub: isSub })
      if (base + extra + 1 > 7) deep = true
      const e = endsAt.get(r)
      if (below && e) items.push({ src: -1, level: base + extra, label: `${text(e)} ${f.word}`, from: e.a, to: e.b })
    }
    if (deep) throw new Error('An outline can have at most eight levels.')
    if (!hasGrand) {
      const grand: Item = { src: -1, level: 0, label: grandLabel, from: first, to: last }
      if (below) items.push(grand)
      else items.unshift(grand)
    }
    // Insert from the bottom up so that the source rows above keep their numbers.
    for (let i = items.length - 1; i >= 0; i--) {
      if (items[i].src >= 0) continue
      let n = 1
      while (i > 0 && items[i - 1].src < 0) { i--; n++ }
      const next = items[i + n]
      insertRows(wb, sheetId, next ? next.src : last + 1, n)
    }
    const rowOf = new Map(items.flatMap((it, i) => (it.src >= 0 ? [[it.src, first + i] as const] : [])))
    items.forEach((it, i) => {
      if (it.src >= 0) return
      const row = first + i
      const r1 = it.label === grandLabel ? (below ? first : first + 1) : rowOf.get(it.from!)!
      const r2 = it.label === grandLabel ? (below ? row - 1 : first + items.length - 1) : rowOf.get(it.to!)!
      const model = rowOf.get(it.from!)!
      for (let c = area.start.col; c <= area.end.col; c++) {
        const styleId = sheet.styleIdAt(model, c)
        const style = c === labelCol ? wb.styles.apply(styleId, { font: { bold: true }, numberFormat: 'General' }) : f.id === 'count' || f.id === 'countNums' ? wb.styles.apply(styleId, { numberFormat: 'General' }) : styleId
        const value = c === labelCol ? it.label! : null
        const formula = columns.includes(c) ? `SUBTOTAL(${f.code},${rangeText({ start: { row: r1, col: c }, end: { row: r2, col: c } })})` : undefined
        wb.setCell(sheetId, row, c, { value, ...(formula ? { formula } : {}), ...(style ? { styleId: style } : {}) })
      }
    })
    const end = first + items.length - 1
    area = { start: area.start, end: { ...area.end, row: end } }
    const levels = outlineLevels(sheet.props.rowGroups)
    for (let i = 0; i < items.length; i++) {
      if (items[i].level > 0) levels.set(first + i, items[i].level)
      else levels.delete(first + i)
    }
    if (!!sheet.props.summaryAbove === below) wb.setSheetProp(sheetId, 'summaryAbove', below ? undefined : true)
    setOutlineLevels(wb, sheet, 'row', levels)
    if (options.pageBreaks) {
      // a new page starts after every group but the last
      const at = items.flatMap((it, i) => (it.src < 0 && it.label !== grandLabel ? [below ? first + i + 1 : first + i] : []))
      const starts = below ? at.slice(0, -1) : at.slice(1)
      const print = sheet.props.print ?? {}
      wb.setSheetProp(sheetId, 'print', { ...print, rowBreaks: [...new Set([...(print.rowBreaks ?? []), ...starts])].sort((a, b) => a - b) })
    }
  }, opts?.origin ?? 'user')
  return area
}

/** Remove All: delete the subtotal rows of a list with their outline and page breaks. Returns the list's range after it. */
export function removeSubtotals(wb: Workbook, sheetId: string, range: RangeAddress, opts?: CmdOpts): RangeAddress | null {
  const sheet = wb.getSheet(sheetId)!
  let left: RangeAddress | null = null
  wb.transact(opts?.label ?? 'Remove subtotals', () => {
    check(sheet, range)
    const rows: number[] = []
    for (let r = range.start.row + 1; r <= range.end.row; r++) if (isSubtotalRow(sheet, range, r)) rows.push(r)
    if (!rows.length) return
    const levels = outlineLevels(sheet.props.rowGroups)
    for (const k of [...levels.keys()]) if (k > range.start.row && k <= range.end.row) levels.delete(k)
    setOutlineLevels(wb, sheet, 'row', levels)
    const print = sheet.props.print
    if (print?.rowBreaks?.length) {
      // breaks next to a subtotal row came with it
      const near = new Set(rows.flatMap((r) => [r, r + 1]))
      const kept = print.rowBreaks.filter((b) => !near.has(b))
      if (kept.length !== print.rowBreaks.length) {
        const next = { ...print, rowBreaks: kept }
        if (!kept.length) delete (next as { rowBreaks?: number[] }).rowBreaks
        wb.setSheetProp(sheetId, 'print', next)
      }
    }
    for (let i = rows.length - 1; i >= 0; i--) {
      let n = 1
      while (i > 0 && rows[i - 1] === rows[i] - 1) { i--; n++ }
      deleteRows(wb, sheetId, rows[i], n)
    }
    left = { start: range.start, end: { ...range.end, row: range.end.row - rows.length } }
  }, opts?.origin ?? 'user')
  return left
}

/** What the dialog starts with: header texts, the grouping column and Excel's default choice (total the last column). */
export function subtotalSetup(wb: Workbook, sheet: Sheet, range: RangeAddress): { headers: string[]; numeric: boolean[]; hasSubtotals: boolean } {
  const headers: string[] = []
  const numeric: boolean[] = []
  for (let c = range.start.col; c <= range.end.col; c++) {
    const v = sheet.getValue(range.start.row, c)
    headers.push(v === null || v === '' ? '' : formatCellValue(v, wb.styles.get(sheet.styleIdAt(range.start.row, c)).numberFormat, userRegion()).text)
    numeric.push(typeof sheet.getValue(range.start.row + 1, c) === 'number')
  }
  let hasSubtotals = false
  for (let r = range.start.row + 1; !hasSubtotals && r <= range.end.row; r++) hasSubtotals = isSubtotalRow(sheet, range, r)
  return { headers, numeric, hasSubtotals }
}
