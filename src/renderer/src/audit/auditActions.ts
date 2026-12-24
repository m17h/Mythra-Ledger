/** Commands for formula auditing, Go To Special, names and advanced sort/filter; every surface runs these ids. */
import { MAX_ROWS, type RangeAddress } from '@core/model/address'
import { absoluteRef, type GoToKind, type GoToResult, type GoToSpecialArg } from '@core/commands'
import { findObject } from '@core/commands/objects'
import { cmd } from '../host/cmd'
import { after, docQuery, isPromise } from '../host/route'
import { register } from '../commands/registry'
import { ctx, navigationUnchanged, runDocOp } from '../commands/actions'
import { beginEdit } from '../editing/session'
import { revealCell } from '../grid/controller'
import { isWholeCols } from '../grid/selection'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { useObjects } from '../objects/state'
import { openMenu } from '../menus/menus'
import { otherEnd, type DrawnArrow } from './draw'
import { hasArrows, removeArrows, trace, useAudit, type CellRef } from './state'

const say = (message: string) => void useUi.getState().showMessage('Mythra Ledger', message)
const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e))
const notEditing = () => !useUi.getState().editing

/** Select ranges that may be many; the first one holds the active cell. */
export function selectAreas(ranges: RangeAddress[], active = ranges[0].start): void {
  const [first, ...rest] = ranges
  useDoc.getState().setSelection({ active, ranges: [...rest, first] })
  revealCell(active)
}

/** Go To Special. Resolves to a message when there is nothing to select. */
export function goToSpecial(arg: GoToSpecialArg, onNothing: (message: string) => void = say): void {
  const still = navigationUnchanged()
  const r = after(docQuery<GoToResult>('goToSpecial', arg), (found) => {
    if (!still()) return
    if (found.message) return onNothing(found.message)
    if (found.objects?.length) {
      const { wb, sheetId } = ctx()
      const o = findObject(wb, sheetId, found.objects.at(-1)!)
      if (o) useObjects.getState().select({ sheetId, id: o.obj.id, kind: o.kind }, found.objects)
      return
    }
    if (found.ranges.length) selectAreas(found.ranges)
  })
  if (isPromise(r)) r.catch((e: unknown) => onNothing(errorText(e)))
}

/** Go to a cell or range, also on another sheet. */
export function goToPlace(p: { sheetId: string; range: RangeAddress }): void {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(p.sheetId)
  if (!sheet) return
  if (sheet.props.hidden) return say(`The sheet "${sheet.name}" is hidden. Unhide it to go there.`)
  doc.setActiveSheet(p.sheetId)
  useDoc.getState().setSelection({ active: p.range.start, ranges: [p.range] })
  revealCell(p.range.start)
}
export const goToCell = (c: CellRef): void => goToPlace({ sheetId: c.sheetId, range: { start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } } })

/** Double-click on a tracer arrow: go to its other end; several cells of other sheets are offered in a menu. */
export function followArrow(d: DrawnArrow, x: number, y: number, sheetId: string, clientX: number, clientY: number): void {
  const places = otherEnd(d, x, y, sheetId)
  if (places.length === 1) return goToPlace(places[0])
  const { workbook } = useDoc.getState()
  openMenu(clientX, clientY, places.slice(0, 40).map((p) => ({ label: absoluteRef(workbook, p.sheetId, p.range), action: () => goToPlace(p) })))
}

/** Put text into the formula being typed, or start one with it. */
export function insertIntoFormula(text: string): void {
  const ui = useUi.getState()
  const e = ui.editing
  if (!e) return void beginEdit({ text: `=${text}`, mode: 'enter' })
  const isFormula = e.text.startsWith('=')
  const before = isFormula ? e.text.slice(0, e.selStart) : '='
  const caret = before.length + text.length
  ui.patchEditing({ text: before + text + (isFormula ? e.text.slice(e.selEnd) : ''), selStart: caret, selEnd: caret, point: null })
}

export function watchSelection(): void {
  const { wb, sheet, sheetId, sel } = ctx()
  const used = sheet.usedRange()
  // Whole columns: just their used part.
  const ranges = sel.ranges.map((r) => (isWholeCols(r) || r.end.row === MAX_ROWS - 1 ? { ...r, end: { ...r.end, row: Math.max(r.start.row, used?.end.row ?? r.start.row) } } : r))
  cmd.addWatches(wb, sheetId, ranges)
}

export function registerAuditActions(): void {
  const D = (id: string, label: string, fn: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled: () => boolean = notEditing) => ({ id, label, run: fn, shortcut, enabled })
  const dialog = useUi.getState().openDialog
  const go = (kind: GoToKind, extra: Partial<GoToSpecialArg> = {}) => () => goToSpecial({ kind, ...extra })
  register([
    D('formulas.tracePrecedents', 'Trace Precedents', () => trace('precedents')),
    D('formulas.traceDependents', 'Trace Dependents', () => trace('dependents')),
    D('formulas.traceError', 'Trace Error', () => trace('error')),
    D('formulas.removeArrows', 'Remove Arrows', (kind) => removeArrows(kind as 'precedents' | 'dependents' | undefined), undefined, () => notEditing() && hasArrows()),
    D('formulas.errorChecking', 'Error Checking…', () => dialog({ type: 'errorChecking' })),
    D('formulas.evaluate', 'Evaluate Formula…', () => {
      const { sheet, sel } = ctx()
      if (sheet.getCell(sel.active.row, sel.active.col)?.formula === undefined) return say('Select a cell that contains a formula, then try again.')
      dialog({ type: 'evaluateFormula' })
    }),
    D('formulas.watchWindow', 'Watch Window', () => useAudit.getState().set({ watchOpen: !useAudit.getState().watchOpen }), undefined, () => true),
    D('formulas.addWatch', 'Add Watch', () => { watchSelection(); useAudit.getState().set({ watchOpen: true }) }),
    D('formulas.circular', 'Circular References', (at) => { const c = (at as CellRef | undefined) ?? useAudit.getState().circular[0]; if (c) goToCell(c) }, undefined, () => notEditing() && useAudit.getState().circular.length > 0),
    D('formulas.defineName', 'Define Name…', () => dialog({ type: 'defineName' })),
    D('formulas.createNames', 'Create from Selection…', () => dialog({ type: 'createNames' }), 'Mod+Shift+F3'),
    D('formulas.useName', 'Use in Formula', (name) => { if (typeof name === 'string') insertIntoFormula(name) }, undefined, () => ctx().wb.names.some((n) => !n.hidden)),
    D('formulas.pasteName', 'Paste Name…', () => { if (ctx().wb.names.some((n) => !n.hidden)) dialog({ type: 'pasteName' }) }, 'F3', () => true),

    D('edit.goToSpecial', 'Go To Special…', () => dialog({ type: 'goToSpecial' })),
    D('edit.selectSpecial', 'Select', (arg) => goToSpecial(arg as GoToSpecialArg)),
    D('edit.selectVisible', 'Select Visible Cells', go('visible'), 'Alt+;'),
    D('edit.selectRegion', 'Select Current Region', go('currentRegion')),
    D('edit.selectArray', 'Select Current Array', go('currentArray')),
    D('edit.selectNotes', 'Select Cells with Notes', go('notes')),
    D('edit.selectRowDifferences', 'Select Row Differences', go('rowDifferences')),
    D('edit.selectColumnDifferences', 'Select Column Differences', go('columnDifferences')),
    D('edit.selectPrecedents', 'Select Precedents', (all) => goToSpecial({ kind: 'precedents', allLevels: all === 'all' })),
    D('edit.selectDependents', 'Select Dependents', (all) => goToSpecial({ kind: 'dependents', allLevels: all === 'all' })),

    D('data.advancedFilter', 'Advanced Filter…', () => dialog({ type: 'advancedFilter' })),
    D('data.filterBySelected', 'Filter by Selected Cell', (by) => runDocOp('filterBySelected', by ?? 'value')),
    D('data.sortBySelected', 'Sort by Selected Cell', (by) => runDocOp('sortBySelected', by ?? 'cellColor'))
  ])
}
