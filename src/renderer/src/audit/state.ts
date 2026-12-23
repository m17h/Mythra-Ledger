/**
 * What formula auditing shows on the grid: tracer arrows, error triangles and the list of circular
 * references. Session only. Everything comes from document queries, so it works on the DocumentHost.
 */
import { create } from 'zustand'
import { formatAddress, quoteSheetName, type CellAddress, type RangeAddress } from '@core/model/address'
import type { CellCheck, ErrorRules, TraceArrow, TraceResult } from '@core/commands'
import type { ChangeSet } from '@core/model/workbook'
import type { TraceItem } from '../host/auditOps'
import { after, docQuery, isPromise } from '../host/route'
import { onDocChange, useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi } from '../state/ui'

export type CellRef = { sheetId: string; row: number; col: number }

export interface AuditState {
  traces: TraceItem[]
  arrows: TraceArrow[]
  marks: { sheetId: string; items: CellCheck[] }
  circular: CellRef[]
  watchOpen: boolean
  set(patch: Partial<AuditState>): void
}

export const useAudit = create<AuditState>((set) => ({
  traces: [], arrows: [], marks: { sheetId: '', items: [] }, circular: [], watchOpen: false, set: (patch) => set(patch)
}))

export const CIRCULAR_WARNING = 'There are one or more circular references where a formula refers to its own cell either directly or indirectly. This might cause them to calculate incorrectly.\n\nTry removing or changing these references, or moving the formulas to different cells.'
export const NO_PRECEDENTS = 'The Trace Precedents command requires that the active cell contain a formula which includes valid references.'
export const NO_DEPENDENTS = 'The Trace Dependents command found no formulas that refer to the active cell.'
export const NO_TRACE_ERROR = 'The Trace Error command requires that the active cell contain a formula which results in an error value.'

const say = (message: string) => void useUi.getState().showMessage('Mythra Ledger', message)
const sameItem = (a: TraceItem, b: Omit<TraceItem, 'levels'>) => a.sheetId === b.sheetId && a.row === b.row && a.col === b.col && a.kind === b.kind

export function cellRefText(c: CellRef, absolute = true): string {
  const doc = useDoc.getState()
  const at = formatAddress(c, absolute, absolute)
  return c.sheetId === doc.activeSheetId ? at : `${quoteSheetName(doc.workbook.getSheet(c.sheetId)?.name ?? '')}!${at}`
}

// ----- tracing ----------------------------------------------------------------------

/** Newest request wins: arrows can arrive after the document has changed again. */
let traceTurn = 0
function loadArrows(traces: TraceItem[], done?: (r: TraceResult[]) => void): void {
  const turn = ++traceTurn
  if (!traces.length) return useAudit.getState().set({ traces, arrows: [] })
  const r = after(docQuery<TraceResult[]>('trace', traces), (results) => {
    if (turn !== traceTurn) return
    // Asking for a level that is not there does not count.
    const kept = traces.map((t, i) => ({ ...t, levels: t.kind === 'error' ? 1 : results[i].levels })).filter((_t, i) => results[i].arrows.length)
    useAudit.getState().set({ traces: kept, arrows: results.flatMap((x) => x.arrows) })
    done?.(results)
  })
  if (isPromise(r)) r.catch(() => {})
}

/** Trace Precedents / Dependents / Error for the active cell; the same command again goes a level deeper. */
export function trace(kind: TraceItem['kind']): void {
  const { activeSheetId: sheetId, selection } = useDoc.getState()
  const at = { sheetId, row: selection.active.row, col: selection.active.col, kind }
  const { traces } = useAudit.getState()
  const had = traces.find((t) => sameItem(t, at))
  const item = { ...at, levels: (had?.levels ?? 0) + 1 }
  const next = [...traces.filter((t) => t !== had), item]
  loadArrows(next, (results) => {
    if (!results[results.length - 1].arrows.length) say(kind === 'precedents' ? NO_PRECEDENTS : kind === 'dependents' ? NO_DEPENDENTS : NO_TRACE_ERROR)
  })
}

/** Remove Arrows: all of the sheet's, or the last level of the active cell's. */
export function removeArrows(kind?: 'precedents' | 'dependents'): void {
  const { activeSheetId: sheetId, selection: { active } } = useDoc.getState()
  const { traces } = useAudit.getState()
  loadArrows(!kind ? traces.filter((t) => t.sheetId !== sheetId)
    : traces.map((t) => (sameItem(t, { sheetId, row: active.row, col: active.col, kind }) ? { ...t, levels: t.levels - 1 } : t)).filter((t) => t.levels > 0))
}
export const hasArrows = (): boolean => { const id = useDoc.getState().activeSheetId; return useAudit.getState().traces.some((t) => t.sheetId === id) }

// ----- error triangles -----------------------------------------------------------------

export const errorRules = (): ErrorRules => useSettings.getState().errorRules

let markTurn = 0
let marksFor = ''
/** Check the cells on screen. `ranges` should reach a little past the edges, so scrolling needs no new query. */
export function loadMarks(sheetId: string, ranges: RangeAddress[], key: string): void {
  if (key === marksFor) return
  marksFor = key
  const turn = ++markTurn
  if (!useSettings.getState().errorChecking) return useAudit.getState().set({ marks: { sheetId, items: [] } })
  const r = after(docQuery<CellCheck[]>('errorMarks', { sheetId, ranges, rules: errorRules() }), (items) => {
    if (turn !== markTurn) return
    const now = useAudit.getState().marks
    if (now.sheetId === sheetId && !now.items.length && !items.length) return
    useAudit.getState().set({ marks: { sheetId, items } })
  })
  if (isPromise(r)) r.catch(() => { marksFor = '' })
}
export function markAt(sheetId: string, at: CellAddress): CellCheck | undefined {
  const { marks } = useAudit.getState()
  return marks.sheetId === sheetId ? marks.items.find((m) => m.row === at.row && m.col === at.col) : undefined
}

// ----- circular references ---------------------------------------------------------------

let circularTurn = 0
/** Reload the list; `warn`: tell the user when their change made the first circular reference. */
export function loadCircular(warn: boolean): void {
  const turn = ++circularTurn
  const r = after(docQuery<CellRef[]>('circular'), (list) => {
    // A newer request must still warn about what this one was asked for.
    if (turn !== circularTurn) { if (warn && list.length && !useAudit.getState().circular.length) loadCircular(true); return }
    const { circular } = useAudit.getState()
    if (!list.length && !circular.length) return
    const first = !circular.length
    useAudit.getState().set({ circular: list })
    if (warn && first && !useUi.getState().dialog) say(CIRCULAR_WARNING)
  })
  if (isPromise(r)) r.catch(() => {})
}

function onChange(cs: ChangeSet): void {
  // Values that arrive later (background recalculation, tiles) change no formula.
  const edit = cs.cells.size > 0 || cs.structural.length > 0 || cs.sheetList || cs.names
  if (edit || useAudit.getState().circular.length) loadCircular(cs.origin === 'user')
  const { traces } = useAudit.getState()
  if (!traces.length) return
  // As in Excel, inserting or deleting cells takes the arrows of that sheet away.
  const moved = new Set(cs.structural.map((s) => s.sheetId))
  const { workbook } = useDoc.getState()
  loadArrows(traces.filter((t) => !moved.has(t.sheetId) && workbook.getSheet(t.sheetId)))
}

/** Follow document changes. Called once at start-up; returns a stop function (tests). */
export function installAuditTracking(): () => void {
  const off = onDocChange(onChange)
  const reset = () => { marksFor = ''; traceTurn++; markTurn++; circularTurn++ }
  const un = useDoc.subscribe((s, prev) => {
    if (s.workbook === prev.workbook) return
    reset()
    useAudit.getState().set({ traces: [], arrows: [], circular: [], marks: { sheetId: '', items: [] } })
    loadCircular(false)
  })
  return () => { off(); un(); reset() }
}
