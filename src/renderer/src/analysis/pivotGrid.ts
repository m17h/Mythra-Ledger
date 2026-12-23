/** PivotTables on the grid: buttons, double-click, dragging items, and the context menu. */
import type { Sheet } from '@core/model/sheet'
import type { RangeAddress } from '@core/model/address'
import { isModern } from '@core/pivot/getPivotData'
import type { PivotAggregation, PivotDef } from '@core/pivot/types'
import { AGG_LABELS, valueFieldName } from '@core/pivot/items'
import { cmd } from '../host/cmd'
import { docCall } from '../host/route'
import { cellRect, filterButtonRect, type Viewport } from '../grid/layout'
import { foldAt, foldRect, pivotButtonAt } from '../grid/pivotMarks'
import { useDoc } from '../state/doc'
import type { MenuItem } from '../state/ui'
import { run } from '../commands/registry'
import { activePivot, editPivot, placeAt, tryPivot, usePivotMenu } from './pivotCalls'
import { SHOW_AS } from './logic'

const inRect = (r: { x: number; y: number; w: number; h: number }, x: number, y: number, m = 0) => x >= r.x - m && x <= r.x + r.w + m && y >= r.y - m && y <= r.y + r.h + m

/** The PivotTable button at a point of the grid. */
export function pivotHit(sheet: Sheet, vp: Viewport, row: number, col: number, x: number, y: number): 'fold' | 'menu' | null {
  if (!sheet.props.pivots?.length) return null
  const cell = cellRect(vp, row, col)
  const zoom = vp.geom.zoom
  if (pivotButtonAt(sheet, row, col) && inRect(filterButtonRect(cell, zoom), x, y)) return 'menu'
  if (!foldAt(sheet, row, col)) return null
  const indent = useDoc.getState().workbook.styles.get(sheet.styleIdAt(row, col)).alignment?.indent ?? 0
  return inRect(foldRect(cell, indent, zoom), x, y, 2) ? 'fold' : null
}

const toggle = (sheet: Sheet, row: number, col: number) => {
  const wb = useDoc.getState().workbook
  const label = foldAt(sheet, row, col) === 'open' ? 'Collapse' : 'Expand'
  void tryPivot((force) => docCall(wb, 'cmd', 'togglePivotItem', cmd.togglePivotItem, [sheet.id, row, col, { label, force }]))
}

/** Handles a press on a button of a report. */
export function pivotPointerDown(sheet: Sheet, vp: Viewport, row: number, col: number, x: number, y: number, box: DOMRect): boolean {
  const hit = pivotHit(sheet, vp, row, col, x, y)
  if (!hit) return false
  const at = { row, col }
  useDoc.getState().setSelection({ active: at, ranges: [{ start: at, end: at }] })
  if (hit === 'fold') toggle(sheet, row, col)
  else {
    const r = filterButtonRect(cellRect(vp, row, col), vp.geom.zoom)
    openPivotMenu(sheet, row, col, box.left + r.x, box.top + r.y + r.h + 2)
  }
  return true
}

export function openPivotMenu(sheet: Sheet, row: number, col: number, x: number, y: number): void {
  const b = pivotButtonAt(sheet, row, col)
  if (b) usePivotMenu.setState({ open: { sheetId: sheet.id, pivotId: b.pivot.id, area: b.area, fields: b.fields, x, y } })
}

type Part = 'value' | 'label' | 'caption' | 'other'
/** What kind of cell this is, from the last report (without reading the data). */
export function pivotPart(p: PivotDef, row: number, col: number): Part {
  const map = p.report
  if (!map) return 'other'
  const r = row - p.location.row
  const c = col - p.location.col
  if (r < map.filterRows) return 'caption'
  const h = r - map.filterRows
  if (h >= map.headerRows) {
    const kind = map.rows[(h - map.headerRows) * 3]
    if (c >= map.labelCols) return kind === 'b' ? 'other' : 'value'
    return 'igc'.includes(kind) ? 'label' : 'other'
  }
  if (c >= map.labelCols && h > 0 && 'igc'.includes(map.cols[(c - map.labelCols) * 3])) return 'label'
  return 'caption'
}

/** Double-click: show the rows behind a value, open or close a group. */
export function pivotDoubleClick(sheet: Sheet, row: number, col: number): boolean {
  const hit = activePivot()
  if (!hit || !isModern(hit.pivot)) return false
  if (foldAt(sheet, row, col)) {
    toggle(sheet, row, col)
    return true
  }
  if (pivotPart(hit.pivot, row, col) !== 'value') return false
  run('pivot.details')
  return true
}

/** Dropping the border of an item label on another label of its field reorders the items. */
export function dropPivotItem(sheet: Sheet, source: RangeAddress, target: RangeAddress): boolean {
  const from = source.start
  const to = target.start
  const p = cmd.pivotAt(useDoc.getState().workbook, sheet.id, from.row, from.col)
  if (!p || !isModern(p) || pivotPart(p, from.row, from.col) !== 'label') return false
  if (source.end.row !== from.row || source.end.col !== from.col) return false
  if (cmd.pivotAt(useDoc.getState().workbook, sheet.id, to.row, to.col)?.id !== p.id) return false
  void (async () => {
    const a = await placeAt(from.row, from.col)
    const b = await placeAt(to.row, to.col)
    if (!a?.item || !a.field || !b?.item || b.field?.toLowerCase() !== a.field.toLowerCase() || a.item === b.item) return
    const after = to.row > from.row || (to.row === from.row && to.col > from.col)
    await editPivot([{ op: 'moveItem', field: a.field, item: a.item, to: after ? { after: b.item } : { before: b.item } }], 'Move Item', { sheetId: sheet.id, pivot: p })
  })()
  return true
}

const sep: MenuItem = { separator: true }
const AGG_MENU: PivotAggregation[] = ['sum', 'count', 'average', 'max', 'min', 'product']

/** Context menu of a report cell; null outside PivotTables the app can change. */
export function pivotCellMenu(): MenuItem[] | null {
  const hit = activePivot()
  if (!hit) return null
  const p = hit.pivot
  const { active } = useDoc.getState().selection
  const edit: MenuItem[] = [{ label: 'Copy', command: 'edit.copy', shortcut: 'Mod+C' }, { label: 'Format Cells…', command: 'format.cells', shortcut: 'Mod+1' }]
  if (p.readOnly) return [...edit, sep, { label: 'About This PivotTable…', command: 'pivot.options' }]
  const part = pivotPart(p, active.row, active.col)
  const end: MenuItem[] = [sep, { label: 'PivotTable Options…', command: 'pivot.options' }, { label: 'Show/Hide Field List', command: 'pivot.fieldList' }]
  const refresh: MenuItem = { label: 'Refresh', command: 'pivot.refresh', shortcut: 'Alt+F5' }
  const filter: MenuItem = {
    label: 'Filter',
    submenu: [
      { label: 'Clear Filter', command: 'pivot.clearFieldFilter' },
      sep,
      { label: 'Keep Only Selected Items', command: 'pivot.keepOnly' },
      { label: 'Hide Selected Items', command: 'pivot.hideItems' },
      sep,
      { label: 'Label Filters…', command: 'pivot.labelFilter' },
      { label: 'Value Filters…', command: 'pivot.valueFilter' },
      { label: 'Top 10…', command: 'pivot.top10' }
    ]
  }
  if (part === 'value') {
    return [
      ...edit, { label: 'Number Format…', command: 'pivot.fieldSettings' }, refresh, sep,
      { label: 'Sort', submenu: [{ label: 'Sort Smallest to Largest', command: 'pivot.sort', arg: 'asc' }, { label: 'Sort Largest to Smallest', command: 'pivot.sort', arg: 'desc' }] },
      sep,
      { label: 'Summarize Values By', submenu: [...AGG_MENU.map((a) => ({ label: AGG_LABELS[a], command: 'pivot.summarizeBy', arg: a })), sep, { label: 'More Options…', command: 'pivot.fieldSettings' }] },
      { label: 'Show Values As', submenu: SHOW_AS.map(([id, label, base]) => ({ label: base ? `${label}…` : label, command: 'pivot.showAs', arg: id })) },
      { label: 'Show Details', command: 'pivot.details' },
      { label: 'Remove Value Field', command: 'pivot.removeField' },
      sep,
      { label: 'Value Field Settings…', command: 'pivot.fieldSettings' },
      ...end
    ]
  }
  if (part === 'label') {
    return [
      ...edit, refresh, sep,
      { label: 'Sort', submenu: [{ label: 'Sort A to Z', command: 'pivot.sort', arg: 'asc' }, { label: 'Sort Z to A', command: 'pivot.sort', arg: 'desc' }] },
      filter,
      { label: 'Expand/Collapse', submenu: [
        { label: 'Expand', command: 'pivot.expand', arg: true }, { label: 'Collapse', command: 'pivot.expand', arg: false }, sep,
        { label: 'Expand Entire Field', command: 'pivot.expandField', arg: true }, { label: 'Collapse Entire Field', command: 'pivot.expandField', arg: false }
      ] },
      { label: 'Move', submenu: [
        { label: 'Move Up', command: 'pivot.moveItem', arg: 'up' }, { label: 'Move Down', command: 'pivot.moveItem', arg: 'down' },
        { label: 'Move to Beginning', command: 'pivot.moveItem', arg: 'first' }, { label: 'Move to End', command: 'pivot.moveItem', arg: 'last' }
      ] },
      sep,
      { label: 'Group…', command: 'pivot.group' }, { label: 'Ungroup', command: 'pivot.ungroup' },
      sep,
      { label: 'Remove Field', command: 'pivot.removeField' },
      { label: 'Field Settings…', command: 'pivot.fieldSettings' },
      ...end
    ]
  }
  return [...edit, refresh, ...(part === 'caption' ? [sep, { label: 'Field Settings…', command: 'pivot.fieldSettings' }] : []), ...end]
}

/** Names of the value fields, for lists. */
export const valueNames = (p: PivotDef): string[] => p.values.map(valueFieldName)
