/** Context-menu items for cells inside a table (Insert / Delete / Table, as in Excel). */
import type { TableDef } from '@core/model/types'
import { lastDataRow } from '@core/model/tables'
import { TOTALS_FUNCTIONS } from '@core/commands'
import type { MenuItem } from '../state/ui'
import { openInsert } from '../slicers/slicerActions'
import { useDoc } from '../state/doc'

export function insertItems(t: TableDef): MenuItem[] {
  const { active } = useDoc.getState().selection
  const last = active.row >= lastDataRow(t)
  const right = active.col === t.range.end.col
  return [
    {
      label: 'Insert',
      submenu: [
        { label: 'Table Columns to the Left', command: 'table.insertColLeft' },
        ...(right ? [{ label: 'Table Column to the Right', command: 'table.insertColRight' }] : []),
        { label: 'Table Rows Above', command: 'table.insertRowAbove' },
        ...(last ? [{ label: 'Table Row Below', command: 'table.insertRowBelow' }] : []),
        { separator: true },
        { label: 'Sheet Rows', command: 'insert.rowsAbove' },
        { label: 'Sheet Columns', command: 'insert.colsLeft' }
      ]
    },
    {
      label: 'Delete',
      submenu: [
        { label: 'Table Columns', command: 'table.deleteCols' },
        { label: 'Table Rows', command: 'table.deleteRows' },
        { separator: true },
        { label: 'Sheet Rows', command: 'delete.rows' },
        { label: 'Sheet Columns', command: 'delete.cols' }
      ]
    },
    {
      label: 'Select',
      submenu: [
        { label: 'Table Column Data', command: 'table.select', arg: 'column' },
        { label: 'Table Row', command: 'table.select', arg: 'row' },
        { label: 'Table Data', command: 'table.select', arg: 'data' },
        { label: 'Entire Table', command: 'table.select', arg: 'all' }
      ]
    }
  ]
}

export function tableItems(t: TableDef): MenuItem[] {
  const { active } = useDoc.getState().selection
  const column = t.columns[active.col - t.range.start.col]
  const totals: MenuItem[] = t.totalsRow && active.row === t.range.end.row
    ? [{ label: 'Total for This Column', submenu: TOTALS_FUNCTIONS.map((f) => ({ label: f.label, command: 'table.totals', arg: f.id, checked: f.id === (column?.totalsFunction ?? 'none') })) }]
    : []
  return [
    { label: 'Totals Row', command: 'table.totalsRow', checked: t.totalsRow },
    ...totals,
    { label: 'Slicer…', disabled: !t.headerRow, action: () => openInsert(false, { table: t.id, sheetId: useDoc.getState().activeSheetId }, column?.name) },
    { label: 'Resize Table…', command: 'table.resize' },
    { label: 'Convert to Range…', command: 'table.convert' }
  ]
}
