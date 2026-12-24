/**
 * Custom views (View > Custom Views): named ways of showing the workbook. A view has every sheet's
 * zoom, headings, panes and visibility and, as chosen when it was made, the print settings and the
 * hidden rows, columns and filter. As in Excel there are none in a workbook with tables.
 */
import type { RangeAddress } from '../model/address'
import { collapsedLines } from '../model/outline'
import { protectionOf } from '../model/protection'
import type { Sheet } from '../model/sheet'
import { MAX_ROWS } from '../model/address'
import { rowIsFiltered } from '../model/tables'
import type { CustomSheetView, CustomView } from '../model/types'
import type { Workbook } from '../model/workbook'
import { applyAutoFilter } from './filter'
import { shiftBreaks } from './print'
import { paneLines, splitAfter, viewAxes, viewPatch, type SheetViewProps, type ViewAxes } from './view'

type Spans = [number, number][]

/** Why custom views cannot be used now; null: they can. */
export const customViewsBlocked = (wb: Workbook): string | null =>
  wb.sheets.some((s) => s.props.tables.length) ? 'Custom views are not available while the workbook has tables.' : null

export function spansOf(lines: Iterable<number>): Spans {
  const out: Spans = []
  for (const i of [...lines].sort((a, b) => a - b)) {
    const last = out.at(-1)
    if (last && i === last[1] + 1) last[1] = i
    else out.push([i, i])
  }
  return out
}
const within = (spans: Spans | undefined) => (i: number) => !!spans?.some(([a, b]) => i >= a && i <= b)

/** Rows hidden by hand: those the filter hides belong to the filter. */
const handHidden = (s: Sheet): Spans => {
  const spans = s.hiddenRows.spans(0, MAX_ROWS - 1), tail = s.props.hiddenFrom ?? MAX_ROWS
  return s.props.autoFilter ? spans.flatMap(([a, b]) => spansOf(Array.from({ length: Math.min(b + 1, tail) - a }, (_, i) => a + i).filter((r) => !rowIsFiltered(s.props, r))).concat(b >= tail ? [[Math.max(a, tail), b]] : [])) : spans
}

/** What the document has of a sheet's view. */
function sheetPart(s: Sheet, print: boolean, hidden: boolean): Partial<CustomSheetView> {
  const p = s.props, rows = handHidden(s), cols = spansOf(s.hiddenCols)
  return {
    ...(p.hidden ? { hidden: true } : {}),
    ...(print ? { print: structuredClone(p.print ?? {}) } : {}),
    ...(hidden && rows.length ? { hiddenRows: rows } : {}),
    ...(hidden && cols.length ? { hiddenCols: cols } : {}),
    ...(hidden && p.autoFilter ? { filter: structuredClone(p.autoFilter) } : {})
  }
}

export interface NewCustomView {
  id: string
  name: string
  print: boolean
  hidden: boolean
  sheetId: string
  /** How the window shows each sheet. */
  sheets: Record<string, CustomSheetView>
}

/** Keep how the workbook is shown now. A view of the same name is replaced. */
export function addCustomView(wb: Workbook, v: NewCustomView): void {
  const name = v.name.trim()
  if (!name) throw new Error('Enter a name for the view.')
  if (name.length > 255) throw new Error('A name of a view can have 255 characters at most.')
  const blocked = customViewsBlocked(wb)
  if (blocked) throw new Error(blocked)
  const view: CustomView = {
    id: v.id, name, print: v.print, hidden: v.hidden, sheetId: v.sheetId,
    sheets: Object.fromEntries(wb.sheets.map((s) => [s.id, { ...(v.sheets[s.id] ?? { zoom: s.props.zoom }), ...sheetPart(s, v.print, v.hidden) }]))
  }
  const rest = (wb.props.customViews ?? []).filter((x) => x.name.toLowerCase() !== name.toLowerCase())
  wb.transact('Add custom view', () => put(wb, [...rest, view]))
}

/** Names Excel keeps for a view in the file (what of them the model could not read). */
const ownName = (id: string) => `z_${id.replace(/-/g, '_')}_.wvu.`.toLowerCase()

export function deleteCustomView(wb: Workbook, id: string): void {
  const list = wb.props.customViews ?? []
  if (!list.some((v) => v.id === id)) return
  wb.transact('Delete custom view', () => {
    put(wb, list.filter((v) => v.id !== id))
    if (wb.names.some((n) => n.name.toLowerCase().startsWith(ownName(id)))) wb.setNames(wb.names.filter((n) => !n.name.toLowerCase().startsWith(ownName(id))))
  })
}

const put = (wb: Workbook, list: CustomView[]): void => wb.setWorkbookProps({ ...wb.props, customViews: list.length ? list : undefined })

/** The part of a view that is in the document. False: protection kept some of it from being applied. */
export function applyCustomView(wb: Workbook, id: string): boolean {
  const view = wb.props.customViews?.find((v) => v.id === id)
  if (!view) throw new Error('That view no longer exists.')
  const blocked = customViewsBlocked(wb)
  if (blocked) throw new Error(blocked)
  let all = true
  wb.transact(`Show view ${view.name}`, () => {
    const known = wb.sheets.filter((s) => view.sheets[s.id]), visible = wb.sheets.some((s) => (view.sheets[s.id] ? !view.sheets[s.id].hidden : !s.props.hidden))
    const changed = known.filter((s) => !!s.props.hidden !== !!view.sheets[s.id].hidden)
    if (changed.length && wb.props.protection?.structure) all = false
    else if (visible) {
      // First what appears: one sheet is always visible.
      for (const s of changed.sort((a, b) => Number(!!b.props.hidden) - Number(!!a.props.hidden))) wb.setSheetProp(s.id, 'hidden', !s.props.hidden)
    }
    for (const s of known) {
      const v = view.sheets[s.id]
      if (!view.hidden && !(view.print && v.print)) continue
      if (protectionOf(s)) { if (JSON.stringify(sheetPart(s, view.print, view.hidden)) !== JSON.stringify({ ...sheetPart(s, view.print, view.hidden), ...documentPart(v) })) all = false; continue }
      if (view.print && v.print && JSON.stringify(v.print) !== JSON.stringify(s.props.print ?? {})) wb.setSheetProp(s.id, 'print', structuredClone(v.print))
      if (view.hidden && !s.props.chartSheet) applyHidden(wb, s, v)
    }
  })
  return all
}

/** How a window shows a sheet in a view. */
export function customSheetView(s: Sheet, v: CustomSheetView, axes: ViewAxes = viewAxes(s, v.zoom)): SheetViewProps {
  const first = v.topLeft ?? { row: v.freeze?.rows ?? 0, col: v.freeze?.cols ?? 0 }, showHeaders = v.showHeaders !== false
  return { view: v.view, zoom: v.zoom, showGridlines: v.showGridlines !== false, showHeaders, freeze: v.freeze, split: v.split && splitAfter(s, v.split, { zoom: v.zoom, showHeaders }, first, axes) }
}

/**
 * Both without a window that knows its scroll positions (Claude, saved actions): keep the workbook as it is set
 * to be shown, and show a view, all of it in the undo step around.
 */
export function keepCustomView(wb: Workbook, v: Omit<NewCustomView, 'sheets'>, active: CustomSheetView['active']): void {
  addCustomView(wb, { ...v, sheets: Object.fromEntries(wb.sheets.map((s) => { const p = s.props; return [s.id, {
    zoom: p.zoom, ...(p.view ? { view: p.view } : {}), ...(p.showGridlines ? {} : { showGridlines: false }), ...(p.showHeaders ? {} : { showHeaders: false }), ...(p.freeze ? { freeze: p.freeze } : {}),
    ...(p.split ? { split: paneLines(s, p.split, p) } : {}), ...(active && s.id === v.sheetId ? { active } : {})
  }] })) })
}
export function showCustomView(wb: Workbook, id: string): { all: boolean; sheetId?: string; active?: CustomSheetView['active'] } {
  const all = applyCustomView(wb, id), view = wb.props.customViews!.find((v) => v.id === id)!
  for (const s of wb.sheets) {
    const v = view.sheets[s.id]
    if (v) for (const [k, now] of Object.entries(viewPatch(customSheetView(s, v)))) if (JSON.stringify(s.props[k as keyof SheetViewProps]) !== JSON.stringify(now)) wb.setSheetProp(s.id, k as keyof SheetViewProps, now as never)
  }
  const sheet = view.sheetId === undefined ? undefined : wb.getSheet(view.sheetId)
  return { all, ...(sheet && !sheet.props.hidden ? { sheetId: sheet.id, active: view.sheets[sheet.id]?.active } : {}) }
}

const documentPart = ({ print, hiddenRows, hiddenCols, filter }: CustomSheetView): Partial<CustomSheetView> => ({ print, hiddenRows, hiddenCols, filter })

function applyHidden(wb: Workbook, s: Sheet, v: CustomSheetView): void {
  const rows = within(v.hiddenRows), cols = within(v.hiddenCols), collapsed = collapsedLines(s.props.rowGroups)
  if (JSON.stringify(s.props.autoFilter) !== JSON.stringify(v.filter) || v.filter) applyAutoFilter(wb, s.id, v.filter && structuredClone(v.filter))
  const filtered = v.filter ? new Set([...s.hiddenRows].filter((r) => rowIsFiltered(s.props, r))) : null
  const tail = v.hiddenRows?.find(([, b]) => b === MAX_ROWS - 1)?.[0]
  if (s.props.hiddenFrom !== tail) wb.setSheetProp(s.id, 'hiddenFrom', tail)
  for (const r of [...s.hiddenRows]) if (!rows(r) && !filtered?.has(r) && !collapsed(r)) wb.setRowHidden(s.id, r, false)
  for (const [a, b] of v.hiddenRows ?? []) if (a !== tail) wb.setRowsHidden(s.id, a, b, true)
  for (const c of [...s.hiddenCols]) if (!cols(c)) wb.setColHidden(s.id, c, false)
  for (const [a, b] of v.hiddenCols ?? []) for (let c = a; c <= b; c++) if (!s.hiddenCols.has(c)) wb.setColHidden(s.id, c, true)
}

/** After rows / columns were inserted or deleted (see adjustSheetState). */
export function adjustCustomViews(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', range: (r: RangeAddress) => RangeAddress | null, line: (i: number) => number | null, band: { at: number; count: number; insert: boolean }): void {
  const list = wb.props.customViews
  if (!list?.some((v) => v.sheets[sheet.id])) return
  const spans = (all: Spans | undefined): Spans | undefined => {
    const out = (all ?? []).flatMap(([a, b]) => {
      const r = range({ start: { row: a, col: a }, end: { row: b, col: b } })
      return r ? [[r.start[axis], r.end[axis]] as [number, number]] : []
    })
    return out.length ? out : undefined
  }
  const span = (s: [number, number] | undefined) => spans(s && [s])?.[0]
  const cell = <T extends { row: number; col: number } | undefined>(c: T): T => { const at = c && line(c[axis]); return (c && at !== null ? { ...c, [axis]: at } : c) as T }
  const adjust = (v: CustomSheetView): CustomSheetView => {
    const n = { ...v }, lines = axis === 'row' ? 'hiddenRows' : 'hiddenCols', titles = axis === 'row' ? 'printTitlesRows' : 'printTitlesCols', breaks = axis === 'row' ? 'rowBreaks' : 'colBreaks', frozen = axis === 'row' ? 'rows' : 'cols'
    if (n[lines]) n[lines] = spans(n[lines])
    n.topLeft = cell(n.topLeft); n.active = cell(n.active)
    if (n.split?.to) n.split = { ...n.split, to: cell(n.split.to) }
    if (n.freeze) n.freeze = { ...n.freeze, [frozen]: band.insert ? n.freeze[frozen] + (band.at < n.freeze[frozen] ? band.count : 0) : n.freeze[frozen] - Math.max(0, Math.min(n.freeze[frozen], band.at + band.count) - band.at) }
    if (n.print) {
      const areas = [n.print.printArea, ...(n.print.extraPrintAreas ?? [])].map((r) => r && range(r)).filter((r): r is RangeAddress => !!r)
      n.print = { ...n.print, printArea: areas[0], extraPrintAreas: areas.length > 1 ? areas.slice(1) : undefined, [titles]: span(n.print[titles]), [breaks]: shiftBreaks(n.print[breaks], band.at, band.count, band.insert) }
    }
    if (n.filter) {
      const r = range(n.filter.range), key = (i: number) => (axis === 'col' ? line(i) : i)
      n.filter = r ? {
        ...n.filter, range: r,
        columns: Object.fromEntries(Object.entries(n.filter.columns).flatMap(([k, c]) => { const i = key(Number(k)); return i === null ? [] : [[i, c]] })),
        ...(n.filter.sort ? { sort: n.filter.sort.flatMap((k) => { const col = key(k.col); return col === null ? [] : [{ ...k, col }] }) } : {})
      } : undefined
    }
    return JSON.parse(JSON.stringify(n)) as CustomSheetView
  }
  put(wb, list.map((v) => (v.sheets[sheet.id] ? { ...v, sheets: { ...v.sheets, [sheet.id]: adjust(v.sheets[sheet.id]) } } : v)))
}
