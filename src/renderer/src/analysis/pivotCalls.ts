/**
 * Changing PivotTables from the window: every change runs where the document lives (here or on
 * the document host), asks before it overwrites cells, and shows refusals as a message.
 */
import { create } from 'zustand'
import type { PivotEdit, PivotFieldInfo, PivotPlace } from '@core/commands'
import { isModern } from '@core/pivot/getPivotData'
import { DEFAULT_PIVOT_STYLE } from '@core/pivot/styles'
import type { PivotDef } from '@core/pivot/types'
import { cmd } from '../host/cmd'
import { docCall, type Maybe } from '../host/route'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { keepValueRefs } from './logic'
import { pivotOfChart } from '@core/charts/pivotChart'
import type { ChartDef } from '@core/model/types'
import { selectedObject, useObjects } from '../objects/state'

export interface PivotHit {
  sheetId: string
  pivot: PivotDef
}

function ctx() {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId) ?? doc.workbook.sheets[0]
  return { wb: doc.workbook, sheet, sheetId: sheet.id, sel: doc.selection }
}

/** The PivotTable of the selected PivotChart. */
export function selectedChartPivot(): PivotHit | null {
  const s = selectedObject(), chart = s?.kind === 'chart' ? (s.obj as ChartDef) : null
  if (!chart?.pivot) return null
  const hit = pivotOfChart(ctx().wb, chart)
  return hit && { sheetId: hit.sheet.id, pivot: hit.pivot }
}

/** The pivot of the selected PivotChart, or the one under the active cell, if any. */
export const activePivot = (): PivotHit | null => selectedChartPivot() ?? cellPivot()

export function useActivePivot(): PivotHit | null {
  useDoc((s) => s.workbook)
  useDoc((s) => s.activeSheetId)
  useDoc((s) => s.selection)
  useDoc((s) => s.version)
  useObjects((s) => s.selected)
  return activePivot()
}

/** The pivot under the active cell, if any. */
export function cellPivot(): PivotHit | null {
  const { wb, sheetId, sel } = ctx()
  const p = cmd.pivotAt(wb, sheetId, sel.active.row, sel.active.col)
  return p ? { sheetId, pivot: p } : null
}

// The Fields pane keeps editing the pivot it was opened for even if the active cell moves off it
// (e.g. a field removal shrinks the report under the cursor).
let last: { sheetId: string; id: string } | null = null
export function rememberPivot(sheetId: string, id: string): void {
  last = { sheetId, id }
}
export function lastPivot(): PivotHit | null {
  return last && pivotOf(last.sheetId, last.id)
}
export function pivotOf(sheetId: string, id: string): PivotHit | null {
  const p = useDoc.getState().workbook.getSheet(sheetId)?.props.pivots?.find((x) => x.id === id)
  return p ? { sheetId, pivot: p } : null
}

export function report(e: unknown): void {
  void useUi.getState().showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e))
}

// (errors of the document host arrive as plain messages)
const isConflict = (e: unknown) => e instanceof Error && /already data in/.test(e.message)

let queue: Promise<void> | null = null
/** Run `fn` after the changes before it: on the document host they take a moment, and a change is made from the definition they leave. */
export function inTurn(fn: () => unknown): Promise<void> {
  const mine: Promise<void> = (queue ? queue.then(fn) : new Promise((ok) => ok(fn()))).then(() => {}, report)
  queue = mine
  return mine.finally(() => { if (queue === mine) queue = null })
}

/** Run a change; when the report would cover data, ask and run it again with `force`. */
export async function tryPivot<T>(run: (force: boolean) => Maybe<T>): Promise<T | undefined> {
  try {
    return await run(false)
  } catch (e) {
    if (!isConflict(e)) return void report(e)
  }
  const b = await useUi.getState().showMessage('Mythra Ledger', 'There’s already data in some of the cells the PivotTable needs. Do you want to replace it?', ['OK', 'Cancel'])
  if (b !== 'OK') return undefined
  try {
    return await run(true)
  } catch (e) {
    return void report(e)
  }
}

/** Reports of older versions take the present look and rules with their first change. */
export const modernize = (p: PivotDef, edits: PivotEdit[]): PivotEdit[] => (isModern(p) ? edits : [{ op: 'set', patch: { style: DEFAULT_PIVOT_STYLE } }, ...edits])

/** Apply edits to a pivot (default: the active one) as one undo step. */
export async function editPivot(edits: PivotEdit[], label = 'Change PivotTable', hit: PivotHit | null = activePivot() ?? lastPivot()): Promise<PivotDef | undefined> {
  if (!hit) return undefined
  const { wb } = ctx()
  edits = modernize(hit.pivot, edits)
  rememberPivot(hit.sheetId, hit.pivot.id)
  return tryPivot((force) => docCall(wb, 'cmd', 'editPivot', cmd.editPivot, [hit.sheetId, hit.pivot.id, edits, { label, force }]))
}

/** Change parts of the active pivot's definition; asks before overwriting cells. */
export async function changePivot(patch: Partial<PivotDef>, label = 'Change PivotTable', then: PivotEdit[] = []): Promise<void> {
  const hit = activePivot() ?? lastPivot()
  if (hit) await editPivot([{ op: 'set', patch: keepValueRefs(hit.pivot, patch) }, ...then], label, hit)
}

/** What a report cell stands for (default: the active cell). */
export async function placeAt(row?: number, col?: number): Promise<PivotPlace | null> {
  const { wb, sheetId, sel } = ctx()
  try {
    return await docCall(wb, 'cmd', 'pivotCell', cmd.pivotCell, [sheetId, row ?? sel.active.row, col ?? sel.active.col], true)
  } catch (e) {
    report(e)
    return null
  }
}

/** The selected items of the active label's field. */
export async function selectedItems(): Promise<{ place: PivotPlace; items: string[] } | null> {
  const { wb, sheetId, sel } = ctx()
  try {
    return await docCall(wb, 'cmd', 'pivotItemsIn', cmd.pivotItemsIn, [sheetId, sel.active, sel.ranges], true)
  } catch (e) {
    report(e)
    return null
  }
}

/** Fields of a pivot, with the items of the fields named. */
export const fieldsOf = (pivot: PivotDef, items: string[] = []): Maybe<PivotFieldInfo[]> => {
  const { source, groups, calcFields, calcItems } = pivot
  return docCall(ctx().wb, 'cmd', 'pivotFields', cmd.pivotFields, [{ source, groups, calcFields, calcItems }, items], true)
}

export interface PivotMenuState {
  sheetId: string
  pivotId: string
  area: 'rows' | 'cols' | 'filters'
  fields: number[]
  x: number
  y: number
}
/** The drop-down of a report caption or filter. */
export const usePivotMenu = create<{ open: PivotMenuState | null }>(() => ({ open: null }))
