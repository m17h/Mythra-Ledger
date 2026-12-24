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
import { isEnabled, register, run } from '../commands/registry'
import { loadedQueries, refreshByHand } from '../data/queries'
import { useDoc, onDocChange } from '../state/doc'
import { useUi } from '../state/ui'
import { isAttached } from '../windows/attached'
import { selectRange } from '../commands/nav'
import { gridCtl } from '../grid/controller'
import { cellRect, filterButtonRect } from '../grid/layout'
import { foldAt, pivotButtonAt } from '../grid/pivotMarks'
import type { PivotAggregation, PivotShowAs, PivotStyleOptions } from '@core/pivot/types'
import { valueFieldName } from '@core/pivot/items'
import { activePivot, changePivot, editPivot, fieldsOf, inTurn, placeAt, report, selectedItems, tryPivot } from './pivotCalls'
import { openPivotMenu } from './pivotGrid'
import { SHOW_AS } from './logic'

export { activePivot, changePivot, lastPivot, rememberPivot } from './pivotCalls'

/** Fields-pane visibility: the pane opens while a pivot cell is selected unless the user closed it. */
export const useAnalysis = create<{ fieldListHidden: boolean }>(() => ({ fieldListHidden: false }))

function ctx() {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId) ?? doc.workbook.sheets[0]
  return { wb: doc.workbook, sheet, sheetId: sheet.id, sel: doc.selection }
}

const notEditing = () => !useUi.getState().editing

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
  // Queries first: PivotTables made from their tables then have the new rows.
  const queries = loadedQueries(wb)
  if (queries.length) await refreshByHand(queries.map((q) => q.id))
  if (useDoc.getState().workbook !== wb) return
  const all = cmd.allPivots(wb).filter((p) => !p.pivot.readOnly)
  if (!all.length) {
    if (!queries.length) useUi.getState().set({ status: 'Nothing to refresh' })
    return
  }
  // Like Excel, growing over existing data needs an explicit "replace contents" confirmation.
  const conflicts = await docCall(wb, 'cmd', 'refreshConflicts', cmd.refreshConflicts, [], true)
  let force = false
  if (conflicts.length) {
    const b = await useUi.getState().showMessage('Mythra Ledger', `There’s already data where ${conflicts.map((c) => c.pivot.name).join(', ')} needs to grow. Do you want to replace the contents of those cells?`, ['OK', 'Cancel'])
    force = b === 'OK'
  }
  const errors = await docCall(wb, 'cmd', 'refreshAllPivots', cmd.refreshAllPivots, [{ force }])
  const names = Object.keys(errors)
  if (names.length) void useUi.getState().showMessage('Mythra Ledger', names.map((n) => `${n}: ${errors[n]}`).join('\n'))
  else useUi.getState().set({ status: `Refreshed ${all.length} PivotTable${all.length === 1 ? '' : 's'}` })
}

/** Refresh one pivot, asking before it overwrites cells it grows into. */
async function refreshOne(sheetId: string, pivot: PivotDef): Promise<void> {
  await tryPivot((force) => docCall(ctx().wb, 'cmd', 'refreshPivot', cmd.refreshPivot, [sheetId, pivot.id, { force }]))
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
  // (once per document, by its first window)
  if (autoInstalled || isAttached()) return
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
      if (!p.pivot.autoRefresh || p.pivot.readOnly) continue
      const source = cmd.resolvePivotSource(wb, p.pivot.source)
      if (source.broken) continue
      const keys = cs.cells.get(source.sheetId)
      const exclude = p.sheetId === source.sheetId ? p.pivot.output : undefined
      if (!keys || !changedRangeIntersects(keys, source.range, exclude)) continue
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

const canEdit = () => { const hit = notEditing() && activePivot(); return !!hit && !hit.pivot.readOnly }
const canShape = canEdit

type Define = (id: string, label: string, fn: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled?: () => boolean) => Parameters<typeof register>[0][number]

function pivotCommands(D: Define): ReturnType<Define>[] {
  const E = (id: string, label: string, fn: (hit: { sheetId: string; pivot: PivotDef }, arg?: unknown) => unknown, enabled = canEdit) => D(id, label, (arg) => inTurn(() => {
    const hit = activePivot()
    return hit && fn(hit, arg)
  }), undefined, enabled)
  const dialog = (what: Extract<Parameters<ReturnType<typeof useUi.getState>['openDialog']>[0], { type: 'pivot' }>['what'], hit: { sheetId: string; pivot: PivotDef }, field?: string) => useUi.getState().openDialog({ type: 'pivot', what, sheetId: hit.sheetId, pivotId: hit.pivot.id, field })
  /** The row or column field a command is about: that of the active cell, else the first one. */
  const fieldHere = async (hit: { pivot: PivotDef }): Promise<string | undefined> => (await placeAt())?.field ?? (hit.pivot.rows[0] ?? hit.pivot.cols[0])?.field
  const need = (text: string) => report(new Error(text))
  const all = (p: PivotDef, patch: Partial<PivotDef['rows'][number]>): Partial<PivotDef> => ({ rows: p.rows.map((f) => ({ ...f, ...patch })) })
  const fieldDialog = (id: string, label: string, what: 'labelFilter' | 'valueFilter' | 'top10') => E(id, label, async (hit) => {
    const f = await fieldHere(hit)
    if (f && ![...hit.pivot.rows, ...hit.pivot.cols].some((x) => x.field.toLowerCase() === f.toLowerCase())) return need('Select an item of a row or column field first.')
    if (f) dialog(what, hit, f)
  }, canShape)
  return [
    E('pivot.layout', 'Report Layout', ({ pivot }, arg) => {
      const layout = arg === 'tabular' || arg === 'outline' ? arg : 'compact'
      const plain = pivot.rows.map(({ layout: _l, subtotalAt: _s, ...f }) => f)
      return changePivot({ layout, rows: plain, valuesLayout: undefined }, 'Report Layout')
    }),
    E('pivot.subtotals', 'Subtotals', ({ pivot }, arg) => changePivot({ subtotals: arg as PivotDef['subtotals'], rows: pivot.rows.map(({ subtotalAt: _a, subtotals: _s, ...f }) => f), cols: pivot.cols.map(({ subtotals: _s, ...f }) => f) }, 'Subtotals')),
    E('pivot.grandTotals', 'Grand Totals', (_hit, arg) => {
      const v = String(arg)
      return changePivot({ rowGrandTotals: v === 'both' || v === 'columns', colGrandTotals: v === 'both' || v === 'rows' }, 'Grand Totals')
    }),
    E('pivot.repeatLabels', 'Repeat All Item Labels', ({ pivot }, on) => changePivot(all(pivot, { repeatLabels: on ? true : undefined }), 'Repeat Item Labels'), canShape),
    E('pivot.blankRows', 'Blank Rows', ({ pivot }, on) => changePivot(all(pivot, { blankRow: on ? true : undefined }), 'Blank Rows'), canShape),
    E('pivot.style', 'PivotTable Style', ({ pivot }, name) => changePivot({ style: typeof name === 'string' ? name : '' }, 'PivotTable Style')),
    E('pivot.styleOption', 'PivotTable Style Options', ({ pivot }, key) => {
      const k = key as keyof PivotStyleOptions
      const now = pivot.styleOptions?.[k] ?? (k === 'rowHeaders' || k === 'colHeaders')
      return changePivot({ styleOptions: { ...pivot.styleOptions, [k]: !now } }, 'PivotTable Style Options')
    }, canShape),
    E('pivot.buttons', '+/- Buttons', ({ pivot }) => changePivot({ options: { ...pivot.options, showButtons: pivot.options?.showButtons === false } }, '+/- Buttons'), canShape),
    E('pivot.headers', 'Field Headers', ({ pivot }) => changePivot({ options: { ...pivot.options, showHeaders: pivot.options?.showHeaders === false } }, 'Field Headers'), canShape),
    E('pivot.autoRefresh', 'Refresh data when source changes', ({ pivot }) => changePivot({ autoRefresh: !pivot.autoRefresh }, 'PivotTable Options')),
    D('pivot.select', 'Select Entire PivotTable', () => {
      const hit = activePivot()
      if (hit?.pivot.output) selectRange(hit.pivot.output, hit.pivot.output.start)
    }),
    D('pivot.delete', 'Delete PivotTable', async () => {
      const hit = activePivot()
      if (!hit) return
      const b = await useUi.getState().showMessage('Mythra Ledger', `Delete ${hit.pivot.name}? Its report cells are cleared.`, ['Delete', 'Cancel'])
      if (b === 'Delete') cmd.deletePivot(ctx().wb, hit.sheetId, hit.pivot.id)
    }),
    E('pivot.clearAll', 'Clear All', () => editPivot([{ op: 'clear' }], 'Clear PivotTable'), canShape),
    E('pivot.clearFilters', 'Clear Filters', () => editPivot([{ op: 'clearFilters' }], 'Clear Filters')),
    E('pivot.clearFieldFilter', 'Clear Filter', async (hit) => { const f = await fieldHere(hit); if (f) await editPivot([{ op: 'clearFilters', field: f }], 'Clear Filter') }),
    E('pivot.rename', 'PivotTable Name', (_hit, name) => editPivot([{ op: 'rename', name: String(name) }], 'Rename PivotTable')),
    E('pivot.options', 'PivotTable Options…', (hit) => dialog('options', hit), () => notEditing() && !!activePivot()),
    E('pivot.move', 'Move PivotTable…', (hit) => dialog('move', hit)),
    E('pivot.pages', 'Show Report Filter Pages…', (hit) => dialog('pages', hit), () => canEdit() && !!activePivot()!.pivot.filters.length),
    E('pivot.calcField', 'Calculated Field…', (hit) => dialog('calcField', hit), canShape),
    E('pivot.calcItem', 'Calculated Item…', async (hit) => dialog('calcItem', hit, await fieldHere(hit)), canShape),
    E('pivot.listFormulas', 'List Formulas', async (hit) => {
      const id = await tryPivot(() => docCall(ctx().wb, 'cmd', 'listPivotFormulas', cmd.listPivotFormulas, [hit.sheetId, hit.pivot.id]))
      if (id) useDoc.getState().setActiveSheet(id)
    }, canShape),
    E('pivot.details', 'Show Details', async (hit) => {
      const { active } = ctx().sel
      const id = await tryPivot(() => docCall(ctx().wb, 'cmd', 'showPivotDetails', cmd.showPivotDetails, [hit.sheetId, active.row, active.col]))
      if (id) useDoc.getState().setActiveSheet(id)
    }),
    E('pivot.fieldSettings', 'Field Settings…', async (hit) => {
      const place = await placeAt()
      if (!place) return
      if (place.field && place.value === undefined) dialog('field', hit, place.field)
      else if (place.value !== undefined && hit.pivot.values[place.value]) useUi.getState().openDialog({ type: 'pivotValueField', sheetId: hit.sheetId, pivotId: hit.pivot.id, index: place.value })
      else {
        const f = await fieldHere(hit)
        if (f) dialog('field', hit, f)
        else need('Select a field of the PivotTable first.')
      }
    }, canShape),
    fieldDialog('pivot.labelFilter', 'Label Filters…', 'labelFilter'),
    fieldDialog('pivot.valueFilter', 'Value Filters…', 'valueFilter'),
    fieldDialog('pivot.top10', 'Top 10…', 'top10'),
    E('pivot.group', 'Group…', async (hit) => {
      const got = await selectedItems()
      if (!got) { const place = await placeAt(); if (place && !place.item) need('Cannot group that selection. Select items of a row or column field.'); return }
      const f = got.place.field!
      const g = hit.pivot.groups?.find((x) => x.name.toLowerCase() === f.toLowerCase())
      const info = (await fieldsOf(hit.pivot)).find((x) => x.name.toLowerCase() === f.toLowerCase())
      if (got.items.length < 2 && (info?.type !== 'text' || (g && g.by !== 'items'))) return dialog('group', hit, f)
      if (g && g.by !== 'items') return dialog('group', hit, f)
      await editPivot([{ op: 'groupItems', field: f, items: got.items }], 'Group')
    }, canShape),
    E('pivot.groupField', 'Group Field…', async (hit) => { const f = await fieldHere(hit); if (f) dialog('group', hit, f) }, canShape),
    E('pivot.ungroup', 'Ungroup', async (hit) => {
      const got = await selectedItems()
      const f = got?.place.field ?? (await fieldHere(hit))
      if (!f) return
      const g = hit.pivot.groups?.find((x) => x.name.toLowerCase() === f.toLowerCase())
      const names = g?.by === 'items' ? got?.items.filter((x) => g.groups.some((y) => y.name.toLowerCase() === x.toLowerCase())) : undefined
      await editPivot([{ op: 'ungroup', field: f, items: names?.length ? names : undefined }], 'Ungroup')
    }, canShape),
    E('pivot.expand', 'Expand/Collapse', async (hit, open) => {
      const { active } = ctx().sel
      const state = foldAt(ctx().sheet, active.row, active.col)
      if (!state) return need('Select an item that has details to show or hide.')
      if ((state === 'open') !== !!open) await tryPivot((force) => docCall(ctx().wb, 'cmd', 'togglePivotItem', cmd.togglePivotItem, [hit.sheetId, active.row, active.col, { force, label: open ? 'Expand' : 'Collapse' }]))
    }, canShape),
    E('pivot.expandField', 'Expand/Collapse Field', async (hit, open) => {
      const f = await fieldHere(hit)
      const axis = f && [hit.pivot.rows, hit.pivot.cols].find((a) => a.some((x) => x.field.toLowerCase() === f.toLowerCase()))
      if (!f || !axis) return
      if (axis.at(-1)!.field.toLowerCase() === f.toLowerCase()) return need('The innermost field has no details to expand or collapse. Select an item of an outer field.')
      await editPivot([{ op: 'expand', field: f, open: !!open }], open ? 'Expand Field' : 'Collapse Field')
    }, canShape),
    E('pivot.sort', 'Sort', async (hit, arg) => {
      const order = arg === 'desc' ? 'desc' as const : 'asc' as const
      const place = await placeAt()
      if (!place) return
      const f = place.item !== undefined ? place.field : place.rowItems.at(-1)?.field ?? (place.role === 'grand' ? hit.pivot.cols.at(-1)?.field : undefined) ?? place.field
      if (!f) return need('Select a cell of a row or column field to sort.')
      const byValue = place.item === undefined && place.value !== undefined && place.rowItems.length
      const at = byValue ? place.colItems.map((x) => x.item) : []
      await editPivot([{ op: 'field', field: f, patch: byValue ? { sortByValue: { value: place.value!, order, ...(at.length ? { at } : {}) }, sort: undefined, order: undefined } : { sort: order, sortByValue: undefined, order: undefined } }], 'Sort')
    }),
    E('pivot.moveItem', 'Move Item', async (_hit, to) => {
      const place = await placeAt()
      if (place?.item !== undefined && place.field) await editPivot([{ op: 'moveItem', field: place.field, item: place.item, to: to as 'up' }], 'Move Item')
    }, canShape),
    ...(['keepOnly', 'hideItems'] as const).map((id) => E(`pivot.${id}`, id === 'keepOnly' ? 'Keep Only Selected Items' : 'Hide Selected Items', async () => {
      const got = await selectedItems()
      if (!got) return
      await editPivot([{ op: 'hideItems', field: got.place.field!, items: got.items, only: id === 'keepOnly' }], 'Filter')
    }, canShape)),
    E('pivot.removeField', 'Remove Field', async (hit) => {
      const place = await placeAt()
      if (!place) return
      const p = hit.pivot
      if (place.value !== undefined && place.item === undefined) return changePivot({ values: p.values.filter((_, i) => i !== place.value) }, 'Remove Field')
      const keep = (f: { field: string }) => f.field.toLowerCase() !== place.field?.toLowerCase()
      await changePivot({ rows: p.rows.filter(keep), cols: p.cols.filter(keep), filters: p.filters.filter(keep) }, 'Remove Field')
    }),
    E('pivot.summarizeBy', 'Summarize Values By', async (hit, agg) => {
      const i = (await placeAt())?.value
      if (i === undefined) return
      await changePivot({ values: hit.pivot.values.map((v, k) => { if (k !== i) return v; const { name, ...rest } = v; const auto = !name || name === valueFieldName({ ...v, name: undefined }); return { ...(auto ? rest : v), agg: agg as PivotAggregation } }) }, 'Summarize Values By')
    }),
    E('pivot.showAs', 'Show Values As', async (hit, mode) => {
      const i = (await placeAt())?.value
      if (i === undefined) return
      const showAs = mode as PivotShowAs
      // Modes compared with a field or item ask for it.
      if (SHOW_AS.find((x) => x[0] === showAs)?.[2]) return useUi.getState().openDialog({ type: 'pivotValueField', sheetId: hit.sheetId, pivotId: hit.pivot.id, index: i, showAs })
      await changePivot({ values: hit.pivot.values.map((v, k) => { if (k !== i) return v; const { showAs: _s, baseField: _f, baseItem: _i, ...rest } = v; return showAs === 'normal' ? rest : { ...rest, showAs } }) }, 'Show Values As')
    }),
    D('pivot.dropDown', 'Filter Menu', () => {
      const { sheet, sel } = ctx()
      const at = sel.active
      const vp = gridCtl.current?.viewport()
      const client = gridCtl.current?.clientRect({ start: at, end: at })
      if (!vp || !client) return
      const cell = cellRect(vp, at.row, at.col)
      const r = filterButtonRect(cell, vp.geom.zoom)
      openPivotMenu(sheet, at.row, at.col, client.x + r.x - cell.x, client.y + r.y - cell.y + r.h + 2)
    }, 'Alt+Down', () => { const { sheet, sel } = ctx(); return notEditing() && !!pivotButtonAt(sheet, sel.active.row, sel.active.col) })
  ]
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
      if (isEnabled('data.refresh')) run('data.refresh')
    }, 'Alt+F5', () => canEdit() || isEnabled('data.refresh')),
    D('pivot.fieldList', 'Field List', () => useAnalysis.setState((s) => ({ fieldListHidden: !s.fieldListHidden }))),
    ...pivotCommands(D),
    D('pivot.changeSource', 'Change Data Source…', () => {
      const hit = activePivot()
      if (hit) useUi.getState().openDialog({ type: 'pivotCreate', pivotId: hit.pivot.id })
    }, undefined, canEdit)
  ])
  installAutoRefresh()
}
