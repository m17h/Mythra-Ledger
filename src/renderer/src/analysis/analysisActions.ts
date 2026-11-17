/**
 * Commands for data analysis: PivotTables, Goal Seek, Flash Fill and Refresh All. Registered next
 * to the core UI commands so the ribbon, keyboard and menus dispatch through `run(id)`.
 */
import { create } from 'zustand'
import { cmd } from '../host/cmd'
import { after, docCall, isPromise } from '../host/route'
import { hostFor } from '../host/current'
import type * as cmdTypes from '@core/commands'
import type { PivotDef } from '@core/pivot/types'
import { changedRangeIntersects } from '../grid/changeIntersection'
import { register } from '../commands/registry'
import { useDoc, onDocChange } from '../state/doc'
import { useUi } from '../state/ui'
import { selectRange } from '../commands/nav'

/** Fields-pane visibility: the pane opens while a pivot cell is selected unless the user closed it. */
export const useAnalysis = create<{ fieldListHidden: boolean }>(() => ({ fieldListHidden: false }))

function ctx() {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId) ?? doc.workbook.sheets[0]
  return { wb: doc.workbook, sheet, sheetId: sheet.id, sel: doc.selection }
}

const notEditing = () => !useUi.getState().editing

/** The pivot under the active cell, if any. */
export function activePivot(): { sheetId: string; pivot: PivotDef } | null {
  const { wb, sheetId, sel } = ctx()
  const p = cmd.pivotAt(wb, sheetId, sel.active.row, sel.active.col)
  return p ? { sheetId, pivot: p } : null
}

function report(e: unknown): void {
  const msg = e instanceof Error ? e.message : String(e)
  void useUi.getState().showMessage('Mythra Ledger', msg)
}

/** Update the active pivot; asks before overwriting cells the new layout would cover. */
export async function changePivot(patch: Partial<PivotDef>, label = 'Change PivotTable'): Promise<void> {
  const hit = activePivot() ?? lastPivot()
  if (!hit) return
  const { wb } = ctx()
  const next = { ...hit.pivot, ...patch }
  const conflict = cmd.pivotConflicts(wb, hit.sheetId, next)
  let force = false
  if (conflict) {
    const b = await useUi.getState().showMessage('Mythra Ledger', 'There’s already data in some of the cells the PivotTable needs. Do you want to replace it?', ['OK', 'Cancel'])
    if (b !== 'OK') return
    force = true
  }
  try {
    cmd.updatePivot(wb, hit.sheetId, hit.pivot.id, patch, { label, force })
    rememberPivot(hit.sheetId, hit.pivot.id)
  } catch (e) {
    report(e)
  }
}

// The Fields pane keeps editing the pivot it was opened for even if the active cell moves off it
// (e.g. a field removal shrinks the report under the cursor).
let last: { sheetId: string; id: string } | null = null
export function rememberPivot(sheetId: string, id: string): void {
  last = { sheetId, id }
}
export function lastPivot(): { sheetId: string; pivot: PivotDef } | null {
  if (!last) return null
  const s = useDoc.getState().workbook.getSheet(last.sheetId)
  const p = s?.props.pivots?.find((x) => x.id === last!.id)
  return p ? { sheetId: last.sheetId, pivot: p } : null
}

function flashFill(): void {
  const { wb, sheetId, sel } = ctx()
  const failed = (e: unknown) => {
    // FlashFillError (or its message from the host) is a user-facing explanation.
    if (e instanceof cmd.FlashFillError || (hostFor(wb) && e instanceof Error)) void useUi.getState().showMessage('Mythra Ledger', e.message)
    else report(e)
  }
  try {
    const r$ = docCall(wb, 'cmd', 'flashFill', cmd.flashFill, [sheetId, sel.active])
    const done = after(r$, (r) => {
      if (r.range) selectRange(r.range, r.range.start)
      useUi.getState().set({ status: `Flash Fill changed ${r.filled.length} cell${r.filled.length === 1 ? '' : 's'}` })
    })
    if (isPromise(done)) done.catch(failed)
  } catch (e) {
    failed(e)
  }
}

async function refreshAll(): Promise<void> {
  const { wb } = ctx()
  const all = cmd.allPivots(wb)
  if (!all.length) {
    useUi.getState().set({ status: 'Nothing to refresh' })
    return
  }
  // Like Excel, growing over existing data needs an explicit "replace contents" confirmation.
  const conflicts = cmd.refreshConflicts(wb)
  let force = false
  if (conflicts.length) {
    const b = await useUi.getState().showMessage('Mythra Ledger', `There’s already data where ${conflicts.map((c) => c.pivot.name).join(', ')} needs to grow. Do you want to replace the contents of those cells?`, ['OK', 'Cancel'])
    force = b === 'OK'
  }
  const errors = cmd.refreshAllPivots(wb, { force })
  const names = Object.keys(errors)
  if (names.length) void useUi.getState().showMessage('Mythra Ledger', names.map((n) => `${n}: ${errors[n]}`).join('\n'))
  else useUi.getState().set({ status: `Refreshed ${all.length} PivotTable${all.length === 1 ? '' : 's'}` })
}

/** Refresh one pivot, asking before it overwrites cells it grows into. */
async function refreshOne(sheetId: string, pivot: PivotDef): Promise<void> {
  const wb = ctx().wb
  let force = false
  if (cmd.pivotConflicts(wb, sheetId, pivot)) {
    const b = await useUi.getState().showMessage('Mythra Ledger', `There’s already data in the cells ${pivot.name} needs. Do you want to replace it?`, ['OK', 'Cancel'])
    if (b !== 'OK') return
    force = true
  }
  try {
    cmd.refreshPivot(wb, sheetId, pivot.id, { force })
  } catch (e) {
    report(e)
  }
}

/**
 * Auto-refresh pivots flagged autoRefresh when their source data changes. Pending pivots from
 * several edits accumulate in one queue; the refresh joins the triggering edit's undo step and
 * never overwrites data (it stops and tells the user instead).
 */
const autoQueue = new Map<string, { sheetId: string; id: string }>()
let autoToken: object | null = null
let autoWorkbook: ReturnType<typeof useDoc.getState>['workbook'] | null = null
let autoTimer: ReturnType<typeof setTimeout> | null = null
let autoInstalled = false
function clearAutoRefresh(): void {
  autoQueue.clear()
  autoToken = null
  autoWorkbook = null
  if (autoTimer) clearTimeout(autoTimer)
  autoTimer = null
}
function installAutoRefresh(): void {
  if (autoInstalled) return
  autoInstalled = true
  useDoc.subscribe((state, previous) => {
    if (state.workbook !== previous.workbook) clearAutoRefresh()
  })
  onDocChange((cs, wb) => {
    if (cs.origin === 'undo' || cs.origin === 'redo' || cs.origin === 'import' || cs.origin === 'system') return
    if (!cs.cells.size) return
    if (autoWorkbook !== wb) {
      clearAutoRefresh()
      autoWorkbook = wb
    }
    let any = false
    // Discover consumers before looking at keys: a sort can change millions of cells.
    for (const p of cmd.allPivots(wb)) {
      if (!p.pivot.autoRefresh || p.pivot.source.broken) continue
      const keys = cs.cells.get(p.pivot.source.sheetId)
      const exclude = p.sheetId === p.pivot.source.sheetId ? p.pivot.output : undefined
      if (!keys || !changedRangeIntersects(keys, p.pivot.source.range, exclude)) continue
      autoQueue.set(p.pivot.id, { sheetId: p.sheetId, id: p.pivot.id })
      any = true
    }
    if (!any) return
    autoToken = wb.historyToken
    if (autoTimer) return
    autoTimer = setTimeout(() => {
      autoTimer = null
      autoWorkbook = null
      const ids = [...autoQueue.values()]
      autoQueue.clear()
      const token = autoToken ?? {}
      autoToken = null
      if (useDoc.getState().workbook !== wb) return
      const problems = cmd.autoRefreshPivots(wb, token, ids)
      const names = Object.keys(problems)
      if (names.length) void useUi.getState().showMessage('Mythra Ledger', `${names.join(', ')} wasn’t refreshed automatically:\n${names.map((n) => problems[n]).join('\n')}\n\nUse PivotTable Analyze › Refresh to update it.`)
    }, 0)
  })
}

export function registerAnalysisActions(): void {
  const D = (id: string, label: string, fn: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled?: () => boolean) => ({ id, label, run: fn, shortcut, enabled })
  register([
    // fx / Shift+F3: Function Arguments for the call being edited, else the Insert Function picker.
    D('insert.function', 'Insert Function…', async (arg) => {
      const before = useDoc.getState(), editing = useUi.getState().editing
      const { openInsertFunction } = await import('./FunctionDialogs')
      const now = useDoc.getState()
      if (now.workbook === before.workbook && now.selection === before.selection && now.activeSheetId === before.activeSheetId && useUi.getState().editing === editing) openInsertFunction(typeof arg === 'string' ? arg : undefined)
    }, 'Shift+F3'),
    D('insert.pivotTable', 'PivotTable…', () => useUi.getState().openDialog({ type: 'pivotCreate' }), undefined, notEditing),
    D('data.refreshAll', 'Refresh All', () => refreshAll(), 'Mod+Alt+F5', notEditing),
    D('data.goalSeek', 'Goal Seek…', () => useUi.getState().openDialog({ type: 'goalSeek' }), undefined, notEditing),
    D('data.flashFill', 'Flash Fill', () => flashFill(), 'Mod+E', notEditing),
    D('pivot.refresh', 'Refresh', () => {
      const hit = activePivot()
      if (hit) return refreshOne(hit.sheetId, hit.pivot)
    }, 'Alt+F5'),
    D('pivot.fieldList', 'Field List', () => useAnalysis.setState((s) => ({ fieldListHidden: !s.fieldListHidden }))),
    D('pivot.layout', 'Report Layout', (arg) => void changePivot({ layout: arg === 'tabular' ? 'tabular' : 'compact' }, 'Report Layout')),
    D('pivot.subtotals', 'Subtotals', (arg) => void changePivot({ subtotals: arg as PivotDef['subtotals'] }, 'Subtotals')),
    D('pivot.grandTotals', 'Grand Totals', (arg) => {
      const v = String(arg)
      void changePivot({ rowGrandTotals: v === 'both' || v === 'columns', colGrandTotals: v === 'both' || v === 'rows' }, 'Grand Totals')
    }),
    D('pivot.autoRefresh', 'Refresh data when source changes', () => {
      const hit = activePivot()
      if (hit) void changePivot({ autoRefresh: !hit.pivot.autoRefresh }, 'PivotTable Options')
    }),
    D('pivot.select', 'Select Entire PivotTable', () => {
      const hit = activePivot()
      if (hit?.pivot.output) selectRange(hit.pivot.output, hit.pivot.output.start)
    }),
    D('pivot.delete', 'Clear PivotTable', async () => {
      const hit = activePivot()
      if (!hit) return
      const b = await useUi.getState().showMessage('Mythra Ledger', `Delete ${hit.pivot.name}? Its report cells are cleared.`, ['Delete', 'Cancel'])
      if (b === 'Delete') cmd.deletePivot(ctx().wb, hit.sheetId, hit.pivot.id)
    }),
    D('pivot.changeSource', 'Change Data Source…', () => {
      const hit = activePivot()
      if (hit) useUi.getState().openDialog({ type: 'pivotCreate', pivotId: hit.pivot.id })
    })
  ])
  installAutoRefresh()
}
