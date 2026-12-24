/** Taking a sheet, or some cells, of an older version into the workbook. One undo step each. */
import { typedFormula } from '../commands/links'
import type { CmdOpts } from '../commands'
import { duplicatePivots } from '../commands/pivot'
import { commentCopier } from '../comments'
import { showLinks } from '../links/text'
import { cellKey, keyToAddress } from '../model/address'
import { tableBox } from '../model/dataTable'
import { PROTECTED_CELL, protectionOf } from '../model/protection'
import { Sheet } from '../model/sheet'
import { findTable } from '../model/tables'
import { isError, type Cell, type CellData, type CellValue, type DefinedName, type SheetProps } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { mapSheetRefs } from '../shapes/refs'
import { tokenize } from '../engine/tokenizer'
import { carry, followRenames } from './compare'

const fieldsOf = (wb: Workbook, vm: number): string => JSON.stringify([...wb.preserved?.rich?.fields.get(vm) ?? []])
/** What a cell shows, with what is kept beside the cells: bytes of a picture, and a stock or place, by the number it has in this file; one that is not in it becomes text. */
function valueHere(from: Workbook, wb: Workbook, v: CellValue): CellValue {
  if (!isError(v)) return v
  const { picture, data } = v, bytes = picture && from.online.pictures.get(picture.src)
  if (bytes && !wb.online.pictures.has(picture.src)) wb.online.pictures.set(picture.src, bytes)
  if (!data) return v
  const facts = fieldsOf(from, data.vm), vm = [data.vm, ...wb.preserved?.rich?.fields.keys() ?? []].find((n) => wb.preserved?.rich?.fields.has(n) && fieldsOf(wb, n) === facts)
  return vm === undefined ? data.text : vm === data.vm ? v : { ...v, data: { ...data, vm } }
}

/** Stay as they are now: they belong to the sheet of today, or to the user's view of it. */
const KEEP: readonly (keyof SheetProps)[] = ['name', 'hidden', 'protection', 'protectedRanges', 'watches', 'chartSheet']

/** Styles of `from`, in `wb`. */
function styleMap(from: Workbook, wb: Workbook): (id: number | undefined) => number | undefined {
  const memo = new Map<number, number>()
  return (id) => {
    if (!id) return undefined
    let to = memo.get(id)
    if (to === undefined) memo.set(id, (to = wb.styles.intern(from.styles.get(id))))
    return to || undefined
  }
}
const dataOf = (from: Workbook, wb: Workbook, c: Cell, style: (id: number | undefined) => number | undefined, follow: ((f: string) => string) | undefined): CellData | undefined => {
  const styleId = style(c.styleId), dress = styleId ? { styleId } : {}
  // Shown by an array: it fills them again.
  if (c.formula === undefined && c.spillParent) return styleId ? { value: null, styleId } : undefined
  const value = valueHere(from, wb, c.value)
  if (c.formula === undefined) return { value, ...dress }
  const formula = follow ? follow(c.formula) : c.formula
  return { value, formula: from.links.length ? typedFormula(wb, showLinks(from.links, formula)) : formula, ...(c.arrayRange ? { arrayRange: structuredClone(c.arrayRange) } : {}), ...dress }
}
const wordsOf = (formula: string): string[] => tokenize(formula).filter((t) => t.type === 'name').map((t) => t.text.toUpperCase())

function sheetNamed(wb: Workbook, name: string): Sheet {
  const s = wb.getSheetByName(name)
  if (!s) throw new Error(`The version has no sheet “${name}”.`)
  return s
}

/**
 * The sheet as it was then takes the place of the one with that name (which formulas elsewhere go on
 * using), or is added when there is none. Protection, and whether it is hidden, stay as they are.
 */
export function restoreSheet(wb: Workbook, from: Workbook, name: string, opts?: CmdOpts): { sheetId: string; added: boolean; missing: string[] } {
  const src = sheetNamed(from, name), current = wb.getSheetByName(src.name), style = styleMap(from, wb)
  if (current && protectionOf(current) && wb.guards) throw new Error(PROTECTED_CELL)
  if (current && !!current.props.chartSheet !== !!src.props.chartSheet) throw new Error(`“${src.name}” is another kind of sheet now. Rename it first.`)
  const follow = followRenames(from, wb), id = current?.id ?? newId('sheet'), used = new Set<string>()
  wb.transact(opts?.label ?? `Restore ${src.name}`, () => {
    if (!current) {
      const s = new Sheet(id, src.name)
      if (src.props.chartSheet) s.props = { ...s.props, chartSheet: true }
      if (src.props.hidden) s.props = { ...s.props, hidden: true }
      wb.insertSheet(s, Math.min(from.sheetIndex(src.id), wb.sheets.length))
    }
    const sheet = wb.getSheet(id)!
    // Queries and charts elsewhere know a table or a PivotTable by its id: one of the same name keeps it.
    const tableIds = new Map(sheet.props.tables.map((t) => [t.name.toUpperCase(), t.id])), pivotIds = new Map(sheet.props.pivots?.map((p) => [p.name.toUpperCase(), p.id]))
    // Things that lie over cells go first, so that nothing refuses the cells below them.
    for (const key of ['tables', 'pivots', 'merges', 'autoFilter', 'advancedFilter'] as const) if (key === 'tables' || key === 'merges' ? sheet.props[key].length : sheet.props[key]) wb.setSheetProp(id, key, (key === 'tables' || key === 'merges' ? [] : undefined) as never)
    for (const key of [...sheet.cells.keys()]) if (!src.cells.has(key)) { const a = keyToAddress(key); wb.setCell(id, a.row, a.col, undefined) }
    for (const [key, c] of src.cells) {
      const a = keyToAddress(key)
      if (tableBox(c) && c.formula === undefined) continue
      const data = dataOf(from, wb, c, style, follow)
      if (data?.formula) for (const w of wordsOf(data.formula)) used.add(w)
      wb.setCell(id, a.row, a.col, data)
    }
    const lines = <T>(now: Map<number, T>, then: Map<number, T>, set: (at: number, v: T | undefined) => void) => { for (const k of [...now.keys()]) if (!then.has(k)) set(k, undefined); for (const [k, v] of then) if (now.get(k) !== v) set(k, v) }
    const styled = (m: Map<number, number>) => new Map([...m].flatMap(([k, v]): [number, number][] => { const to = style(v); return to ? [[k, to]] : [] }))
    lines(sheet.rowHeights, src.rowHeights, (r, v) => wb.setRowHeight(id, r, v))
    lines(sheet.colWidths, src.colWidths, (c, v) => wb.setColWidth(id, c, v, src.bestFit.has(c)))
    for (const c of src.colWidths.keys()) if (sheet.bestFit.has(c) !== src.bestFit.has(c)) wb.setColWidth(id, c, src.colWidths.get(c), src.bestFit.has(c))
    lines(sheet.rowStyles, styled(src.rowStyles), (r, v) => wb.setRowStyle(id, r, v))
    lines(sheet.colStyles, styled(src.colStyles), (c, v) => wb.setColStyle(id, c, v))
    // Rows hidden one by one, then the hidden rest of the sheet, which would swallow those beyond it.
    const single = new Set(src.hiddenRows)
    for (const r of [...sheet.hiddenRows]) if (!single.has(r)) wb.setRowHidden(id, r, false)
    if (sheet.props.hiddenFrom !== src.props.hiddenFrom) wb.setSheetProp(id, 'hiddenFrom', src.props.hiddenFrom)
    for (const r of src.hiddenRows) wb.setRowHidden(id, r, true)
    for (const c of [...sheet.hiddenCols]) if (!src.hiddenCols.has(c)) wb.setColHidden(id, c, false)
    for (const c of src.hiddenCols) wb.setColHidden(id, c, true)

    const props = structuredClone(src.props)
    if (follow) Object.assign(props, mapSheetRefs(props, follow))
    // Its own table names are free again; one that another sheet has now gets a new one.
    props.tables = props.tables.map((t) => {
      let name = t.name
      for (let n = 2; findTable(wb, name); n++) name = `${t.name}_${n}`
      return { ...t, name, id: tableIds.get(t.name.toUpperCase()) ?? t.id }
    })
    const ids = props.pivots?.map((p) => pivotIds.get(p.name.toUpperCase()) ?? p.id) ?? []
    props.charts = props.charts.map((c) => { const i = c.pivot ? props.pivots?.findIndex((p) => p.id === c.pivot!.id) ?? -1 : -1; return i < 0 ? c : { ...c, pivot: { ...c.pivot!, id: ids[i] } } })
    for (const key of new Set([...Object.keys(sheet.props), ...Object.keys(props)]) as Set<keyof SheetProps>) {
      if (KEEP.includes(key) || key === 'pivots') continue
      wb.setSheetProp(id, key, props[key] as never)
    }
    // Table styles of its own that are gone since come along.
    const known = new Set(wb.props.tableStyles?.map((s) => s.name.toLowerCase())), styles = new Set([...props.tables.map((t) => t.styleName), ...props.pivots?.map((p) => p.style) ?? []].map((s) => s?.toLowerCase()))
    const missing = (from.props.tableStyles ?? []).filter((s) => styles.has(s.name.toLowerCase()) && !known.has(s.name.toLowerCase()))
    if (missing.length) wb.setWorkbookProps({ ...wb.props, tableStyles: [...wb.props.tableStyles ?? [], ...missing] })
    if (props.pivots?.length) wb.setSheetProp(id, 'pivots', duplicatePivots(wb, props.pivots)!.map((p, i) => {
      const s = props.pivots![i].source, at = from.getSheet(s.sheetId), here = at && (at === src ? wb.getSheet(id) : wb.getSheetByName(at.name))
      const table = s.table && at?.props.tables.find((t) => t.id === s.table)?.name
      const source = { ...s, sheetId: here?.id ?? '', ...(table ? { table: findTable(wb, table)?.table.id } : {}), ...(here ? {} : { broken: true }) }
      return { ...p, id: ids[i], source }
    }) as never)

    const copied = commentCopier(wb)
    const marks = <T>(now: Map<number, T>, then: Map<number, T>, set: (row: number, col: number, v: T | undefined) => void) => { for (const k of new Set([...now.keys(), ...then.keys()])) { const a = keyToAddress(k); set(a.row, a.col, then.get(k)) } }
    marks(sheet.comments, new Map(), (r, c) => wb.setComment(id, r, c, undefined))
    marks(new Map(), src.comments, (r, c, v) => wb.setComment(id, r, c, v && copied(v, id, r, c)))
    marks(sheet.hyperlinks, src.hyperlinks, (r, c, v) => wb.setHyperlink(id, r, c, v && { ...v }))

    // Names of the sheet itself, and those its formulas use that are gone since.
    const has = new Set(wb.names.filter((n) => !n.scopeSheetId).map((n) => n.name.toUpperCase()))
    const local = from.names.filter((n) => n.scopeSheetId === src.id).map((n): DefinedName => ({ ...n, scopeSheetId: id }))
    const lost = from.names.filter((n) => !n.scopeSheetId && !n.hidden && used.has(n.name.toUpperCase()) && !has.has(n.name.toUpperCase()))
    if (local.length || lost.length || wb.names.some((n) => n.scopeSheetId === id)) wb.setNames([...wb.names.filter((n) => n.scopeSheetId !== id), ...local, ...lost])
  }, opts?.origin ?? 'user')
  return { sheetId: id, added: !current, missing: missingSheets(wb, from, src, follow) }
}

/** Sheets the formulas of `src` read that are not there any more. */
function missingSheets(wb: Workbook, from: Workbook, src: Sheet, follow?: (f: string) => string): string[] {
  const gone = from.sheets.filter((s) => s !== src && !wb.getSheetByName(s.name)).map((s) => s.name), out = new Set<string>()
  if (!gone.length) return []
  for (const c of src.cells.values()) if (c.formula !== undefined) for (const n of gone) if (!out.has(n) && (follow ? follow(c.formula) : c.formula).toUpperCase().includes(n.toUpperCase())) out.add(n)
  return [...out]
}

/** An array formula that goes elsewhere fills cells there. */
const moved = (d: CellData | undefined, dRow: number, dCol: number): CellData | undefined => (d?.arrayRange && (dRow || dCol) ? { ...d, arrayRange: { start: { row: d.arrayRange.start.row + dRow, col: d.arrayRange.start.col + dCol }, end: { row: d.arrayRange.end.row + dRow, col: d.arrayRange.end.col + dCol } } } : d)
/** Contents and formats of some cells as they were then. `from`: where a cell was, when rows or columns before it came or went since. */
export function restoreCells(wb: Workbook, from: Workbook, picked: { sheet: string; was?: string; cells: { row: number; col: number; from?: { row: number; col: number } }[] }[], opts?: CmdOpts): number {
  const style = styleMap(from, wb), carried = carry(from, wb)
  let n = 0
  wb.transact(opts?.label ?? 'Restore cells', () => {
    for (const p of picked) {
      const src = from.getSheetByName(p.was ?? p.sheet), to = wb.getSheetByName(p.sheet)
      if (!to) throw new Error(`There is no sheet “${p.sheet}” to put the cells on. Restore the whole sheet.`)
      const follow = src && ((f: string) => carried.formula(f, src))
      for (const { row, col, from: was } of p.cells) {
        const c = src?.cells.peek(cellKey(was?.row ?? row, was?.col ?? col))
        wb.setCell(to.id, row, col, c && !(tableBox(c) && c.formula === undefined) ? moved(dataOf(from, wb, c, style, follow), row - (was?.row ?? row), col - (was?.col ?? col)) : undefined)
        n++
      }
    }
  }, opts?.origin ?? 'user')
  return n
}
