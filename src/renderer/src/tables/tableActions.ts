/**
 * Commands for tables, outlines and Subtotal: ribbon, context menus and keyboard all run these ids.
 */
import { rangesIntersect, MAX_COLS, MAX_ROWS } from '@core/model/address'
import { findTable, firstDataRow, lastDataRow, tableAt, tableDataRange } from '@core/model/tables'
import type { TableDef } from '@core/model/types'
import { cmd } from '../host/cmd'
import { isEnabled, register, run } from '../commands/registry'
import { runDocOp } from '../commands/actions'
import { selectRange } from '../commands/nav'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { gridCtl } from '../grid/controller'
import { cellRect, filterButtonRect } from '../grid/layout'
import { filterButtonsAt } from '../grid/tableLook'
import { isWholeCols, isWholeRows } from '../grid/selection'
import { selectedCols, selectedRows } from './tableModel'

function ctx() {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId) ?? doc.workbook.sheets[0]
  return { wb: doc.workbook, sheet, sheetId: sheet.id, sel: doc.selection }
}
const notEditing = () => !useUi.getState().editing

/** The table under the active cell. */
export function activeTable(): TableDef | undefined {
  const { sheet, sel } = ctx()
  return tableAt(sheet, sel.active.row, sel.active.col)
}
const inTable = () => notEditing() && !!activeTable()

/** Run a document command; a refusal ("would shift cells in a table…") becomes a message. */
export function attempt(fn: () => void | Promise<void>): void {
  const show = (e: unknown) => void useUi.getState().showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e))
  try {
    const r = fn()
    if (r) r.catch(show)
  } catch (e) {
    show(e)
  }
}

/** Something to clear or reapply: the active table's filter, or the sheet's own. */
export function filterState(): { on: boolean; active: boolean } {
  const { sheet } = ctx()
  const t = activeTable()
  if (t) return { on: t.headerRow && t.filterButton !== false, active: Object.keys(t.filter?.columns ?? {}).length > 0 || !!t.filter?.sort?.length || !!sheet.props.advancedFilter }
  return { on: !!sheet.props.autoFilter, active: !!sheet.props.autoFilter || !!sheet.props.advancedFilter }
}

const hasGroups = () => { const p = ctx().sheet.props; return p.rowGroups.length > 0 || p.colGroups.length > 0 }

function groupSelection(ungroup: boolean): void {
  const { sel } = ctx()
  const axis = sel.ranges.every(isWholeRows) ? 'row' : sel.ranges.every(isWholeCols) ? 'col' : null
  if (!axis) return useUi.getState().openDialog({ type: 'group', ungroup })
  applyGroup(axis, ungroup)
}

export function applyGroup(axis: 'row' | 'col', ungroup: boolean): void {
  const { wb, sheetId, sel } = ctx()
  attempt(() => {
    wb.transact(ungroup ? 'Ungroup' : 'Group', () => {
      for (const r of sel.ranges) (ungroup ? cmd.ungroupLines : cmd.groupLines)(wb, sheetId, axis, r.start[axis], r.end[axis])
    })
  })
}

/** Detail commands act on the last selected range. */
const detailRange = () => { const { sel } = ctx(); return sel.ranges[sel.ranges.length - 1] }

export function registerTableActions(): void {
  const D = (id: string, label: string, fn: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled?: () => boolean) => ({ id, label, run: fn, shortcut, enabled })
  const withTable = (fn: (t: TableDef, arg?: unknown) => void) => (arg?: unknown) => { const t = activeTable(); if (t) fn(t, arg) }
  const dialog = useUi.getState().openDialog
  register([
    D('insert.table', 'Table…', (style) => {
      // In a table there is nothing to create: a style from the gallery is applied to it instead.
      const t = activeTable()
      if (!t) return dialog({ type: 'createTable', styleName: typeof style === 'string' ? style : undefined })
      if (typeof style === 'string') cmd.setTableOptions(ctx().wb, t.id, { styleName: style }, { label: 'Table style' })
      else void useUi.getState().showMessage('Mythra Ledger', `These cells already belong to the table "${t.name}".`)
    }, 'Mod+T', notEditing),
    D('table.rename', 'Table Name', (name) => withTable((t) => { if (String(name).trim() !== t.name) attempt(() => cmd.renameTable(ctx().wb, t.id, String(name).trim())) })(), undefined, inTable),
    D('table.resize', 'Resize Table…', withTable((t) => dialog({ type: 'resizeTable', tableId: t.id })), undefined, inTable),
    D('table.convert', 'Convert to Range', async () => {
      const t = activeTable()
      if (!t) return
      const b = await useUi.getState().showMessage('Mythra Ledger', 'Do you want to convert the table to a normal range?', ['Yes', 'No'])
      if (b === 'Yes' && findTable(ctx().wb, t.id)) cmd.convertTableToRange(ctx().wb, t.id)
    }, undefined, inTable),
    D('table.style', 'Table Style', withTable((t, name) => cmd.setTableOptions(ctx().wb, t.id, { styleName: typeof name === 'string' ? name : null }, { label: 'Table style' })), undefined, inTable),
    D('table.option', 'Table Style Options', withTable((t, key) => {
      const k = key as 'headerRow' | 'totalsRow' | 'showBandedRows' | 'showBandedColumns' | 'showFirstColumn' | 'showLastColumn' | 'filterButton'
      const now = k === 'filterButton' ? t.filterButton !== false : !!t[k]
      attempt(() => cmd.setTableOptions(ctx().wb, t.id, { [k]: !now }))
    }), undefined, inTable),
    D('table.totalsRow', 'Total Row', withTable((t) => attempt(() => cmd.setTableOptions(ctx().wb, t.id, { totalsRow: !t.totalsRow }))), 'Mod+Shift+T', inTable),
    D('table.totals', 'Total Row Function', withTable((t, fn) => cmd.setTotalsFunction(ctx().wb, t.id, ctx().sel.active.col - t.range.start.col, String(fn))), undefined, () => { const t = activeTable(); return notEditing() && !!t?.totalsRow && ctx().sel.active.row === t.range.end.row }),
    D('table.insertRowAbove', 'Table Rows Above', withTable((t) => {
      const r = selectedRows(t, ctx().sel.ranges)
      if (r) attempt(() => cmd.insertTableRows(ctx().wb, t.id, r.from, r.to - r.from + 1))
    }), undefined, () => inTable() && !!selectedRows(activeTable()!, ctx().sel.ranges)),
    D('table.insertRowBelow', 'Table Row Below', withTable((t) => attempt(() => cmd.insertTableRows(ctx().wb, t.id, lastDataRow(t) + 1))), undefined, inTable),
    D('table.insertColLeft', 'Table Columns to the Left', withTable((t) => {
      const c = selectedCols(t, ctx().sel.ranges)
      if (c) attempt(() => cmd.insertTableColumns(ctx().wb, t.id, c.from, c.to - c.from + 1))
    }), undefined, inTable),
    D('table.insertColRight', 'Table Column to the Right', withTable((t) => attempt(() => cmd.insertTableColumns(ctx().wb, t.id, t.range.end.col + 1))), undefined, inTable),
    D('table.deleteRows', 'Delete Table Rows', withTable((t) => {
      const r = selectedRows(t, ctx().sel.ranges)
      if (r) attempt(() => cmd.deleteTableRows(ctx().wb, t.id, r.from, r.to))
    }), undefined, () => inTable() && !!selectedRows(activeTable()!, ctx().sel.ranges)),
    D('table.deleteCols', 'Delete Table Columns', withTable((t) => {
      const c = selectedCols(t, ctx().sel.ranges)
      if (c) attempt(() => cmd.deleteTableColumns(ctx().wb, t.id, c.from, c.to))
    }), undefined, inTable),
    D('table.select', 'Select', withTable((t, what) => {
      const { sel } = ctx()
      const data = tableDataRange(t) ?? t.range
      if (what === 'all') selectRange(t.range, sel.active, false)
      else if (what === 'row') selectRange({ start: { row: sel.active.row, col: t.range.start.col }, end: { row: sel.active.row, col: t.range.end.col } }, sel.active, false)
      else if (what === 'column') selectRange({ start: { row: firstDataRow(t), col: sel.active.col }, end: { row: lastDataRow(t), col: sel.active.col } }, { row: firstDataRow(t), col: sel.active.col }, false)
      else selectRange(data, data.start, false)
    }), undefined, inTable),
    D('data.removeDuplicates', 'Remove Duplicates…', () => dialog({ type: 'removeDuplicates' }), undefined, notEditing),
    D('data.clearFilter', 'Clear Filter', () => runDocOp('clearFilter'), undefined, () => filterState().active),
    D('data.reapplyFilter', 'Reapply', () => runDocOp('reapplyFilter'), 'Mod+Alt+L', () => filterState().active),
    D('data.filterMenu', 'Filter Menu', () => {
      const { sheet, sheetId, sel } = ctx()
      const vp = gridCtl.current?.viewport()
      const client = gridCtl.current?.clientRect({ start: sel.active, end: sel.active })
      const b = filterButtonsAt(sheet, sel.active.row, sel.active.col)
      if (!vp || !client || !b) return
      const cell = cellRect(vp, sel.active.row, sel.active.col)
      const r = filterButtonRect(cell, vp.geom.zoom)
      useUi.getState().set({ filterMenu: { sheetId, tableId: b.tableId, col: sel.active.col, x: client.x + r.x - cell.x, y: client.y + r.y - cell.y + r.h + 2 } })
    }, 'Alt+Down', () => { const { sheet, sel } = ctx(); return notEditing() && !!filterButtonsAt(sheet, sel.active.row, sel.active.col) }),

    // ----- outline -----
    D('data.group', 'Group…', () => (isEnabled('pivot.group') ? void run('pivot.group') : groupSelection(false)), 'Shift+Alt+Right', notEditing),
    D('data.ungroup', 'Ungroup…', () => (isEnabled('pivot.ungroup') ? void run('pivot.ungroup') : groupSelection(true)), 'Shift+Alt+Left', () => notEditing() && (hasGroups() || isEnabled('pivot.ungroup'))),
    D('data.autoOutline', 'Auto Outline', async () => {
      const { wb, sheetId } = ctx()
      if (hasGroups()) {
        const b = await useUi.getState().showMessage('Mythra Ledger', 'Modify existing outline?', ['OK', 'Cancel'])
        if (b !== 'OK') return
      }
      const r = detailRange()
      attempt(() => cmd.autoOutline(wb, sheetId, isWholeCols(r) || isWholeRows(r) ? undefined : r))
    }, undefined, notEditing),
    D('data.clearOutline', 'Clear Outline', () => {
      const { wb, sheetId } = ctx()
      const r = detailRange()
      const single = r.start.row === r.end.row && r.start.col === r.end.col
      const whole = r.start.row === 0 && r.end.row === MAX_ROWS - 1 && r.start.col === 0 && r.end.col === MAX_COLS - 1
      attempt(() => cmd.clearOutline(wb, sheetId, single || whole ? undefined : r))
    }, undefined, () => notEditing() && hasGroups()),
    D('data.showDetail', 'Show Detail', () => attempt(() => cmd.setDetail(ctx().wb, ctx().sheetId, detailRange(), true)), undefined, () => notEditing() && hasGroups() && cmd.hasDetail(ctx().sheet, detailRange(), true)),
    D('data.hideDetail', 'Hide Detail', () => attempt(() => cmd.setDetail(ctx().wb, ctx().sheetId, detailRange(), false)), undefined, () => notEditing() && hasGroups() && cmd.hasDetail(ctx().sheet, detailRange(), false)),
    D('data.outlineSettings', 'Outline Settings…', () => dialog({ type: 'outlineSettings' }), undefined, notEditing),
    D('data.outlineSymbols', 'Outline Symbols', () => { const { wb, sheetId, sheet } = ctx(); cmd.setSheetView(wb, sheetId, { hideOutline: !sheet.props.hideOutline }) }, 'Mod+8', () => notEditing() && hasGroups()),
    D('data.subtotal', 'Subtotal…', () => dialog({ type: 'subtotal' }), undefined, () => {
      // Excel turns Subtotal off inside tables.
      const { sheet, sel } = ctx()
      const r = sel.ranges[sel.ranges.length - 1]
      return notEditing() && !sheet.props.tables.some((t) => rangesIntersect(t.range, r))
    })
  ])
}
