/** Commands for data from outside the workbook. */
import * as core from '@core/commands'
import { tableAt } from '@core/model/tables'
import type { QueryDef } from '@core/query'
import { register } from '../commands/registry'
import { useDoc } from '../state/doc'
import { selectedSheet } from '../state/selectors'
import { useUi } from '../state/ui'
import { dataApi } from './access'
import { combineQueries, fromFile, fromFolder, fromTable, usable } from './getData'
import { cancelRefresh, refreshByHand, useQueries } from './queries'

const notEditing = (): boolean => !useUi.getState().editing
const outside = (): boolean => notEditing() && !!dataApi()

/** The query whose table the active cell is in. */
export function activeQuery(): QueryDef | undefined {
  const s = useDoc.getState(), a = s.selection.active, t = tableAt(selectedSheet(s), a.row, a.col)
  return t && core.queryOfTable(s.workbook, t.id)
}

async function forget(): Promise<void> {
  const b = await useUi.getState().showMessage('Clear Permissions', 'Forget which documents may read other files and web addresses? Every document asks again the next time it is opened.', ['Clear', 'Cancel'])
  if (b === 'Clear') { await dataApi()?.forget(); useUi.getState().set({ status: 'Every document asks again before it reads external data' }) }
}

export function registerDataActions(): void {
  register([
    { id: 'data.editLinks', label: 'Workbook Links…', run: () => useUi.getState().openDialog({ type: 'editLinks' }), enabled: () => notEditing() && useDoc.getState().workbook.links.length > 0 },
    { id: 'data.fromText', label: 'From Text/CSV…', run: () => fromFile('text'), enabled: outside },
    { id: 'data.fromWorkbook', label: 'From Workbook…', run: () => fromFile('workbook'), enabled: outside },
    { id: 'data.fromJson', label: 'From JSON…', run: () => fromFile('json'), enabled: outside },
    { id: 'data.fromSqlite', label: 'From SQLite Database…', run: () => fromFile('sqlite'), enabled: outside },
    { id: 'data.fromFolder', label: 'From Folder…', run: () => fromFolder(), enabled: outside },
    { id: 'data.fromWeb', label: 'From Web…', run: () => useUi.getState().openDialog({ type: 'queryWeb' }), enabled: outside },
    { id: 'data.fromTable', label: 'From Table/Range…', run: () => fromTable(), enabled: notEditing },
    { id: 'data.appendQueries', label: 'Append Queries…', run: () => combineQueries('append'), enabled: () => notEditing() && usable(useDoc.getState().workbook).length > 1 },
    { id: 'data.mergeQueries', label: 'Merge Queries…', run: () => combineQueries('join'), enabled: () => notEditing() && usable(useDoc.getState().workbook).length > 1 },
    { id: 'data.queries', label: 'Queries & Connections', run: () => useQueries.setState((s) => ({ pane: !s.pane })) },
    { id: 'data.refresh', label: 'Refresh', run: () => { const q = activeQuery(); return q && refreshByHand([q.id]) }, enabled: () => notEditing() && !!activeQuery() && !activeQuery()!.excel?.why },
    { id: 'data.cancelRefresh', label: 'Cancel Refresh', run: () => cancelRefresh(), enabled: () => Object.keys(useQueries.getState().running).length > 0 },
    { id: 'data.queryProperties', label: 'Query Properties…', run: () => { const q = activeQuery(); if (q) useUi.getState().openDialog({ type: 'queryProperties', id: q.id }) }, enabled: () => notEditing() && !!activeQuery() },
    { id: 'data.forgetTrust', label: 'Clear Permissions of All Documents…', run: () => forget(), enabled: outside }
  ])
}
