/**
 * Queries in the window: refreshing them (by hand, on opening, every few minutes), what is running
 * and what went wrong. Nothing runs before the user has allowed what the query reads.
 */
import { create } from 'zustand'
import * as core from '@core/commands'
import type { QueryDef } from '@core/query'
import { fileConnections, type FileConnection } from '@core/io/queriesXml'
import type { Workbook } from '@core/model/workbook'
import { sourceText } from '../../../shared/dataSources'
import { errorText, showSheet } from '../state/helpers'
import { hostFor } from '../host/current'
import { docCall } from '../host/route'
import { onDocChange, useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { accessReady, allow, may, asksFor, onAllowed, reviewWanted, want } from './access'
import { allowedAll, Cancelled, outsideOf, QuerySession } from './queryRun'

export interface Running { step: number; of: number; writing?: boolean }
interface QueriesState {
  pane: boolean
  /** Queries being refreshed, or waiting for their turn. */
  running: Record<string, Running>
  /** Why the last refresh of a query failed. */
  errors: Record<string, string>
}
export const useQueries = create<QueriesState>(() => ({ pane: false, running: {}, errors: {} }))

export const queriesOf = (wb: Workbook): QueryDef[] => wb.props.queries ?? []
const current = (wb: Workbook): boolean => useDoc.getState().workbook === wb
/** When queries were last refreshed (or tried) in this window. */
const tried = new WeakMap<Workbook, Map<string, number>>()
const triedOf = (wb: Workbook) => { let m = tried.get(wb); if (!m) tried.set(wb, (m = new Map())); return m }

let session: QuerySession | null = null, turn: Promise<unknown> = Promise.resolve()

const set = (id: string, r: Running | null) => useQueries.setState((s) => { const running = { ...s.running }; if (r) running[id] = r; else delete running[id]; return { running } })
const setError = (id: string, text: string | null) => useQueries.setState((s) => { const errors = { ...s.errors }; if (text === null) delete errors[id]; else errors[id] = text; return { errors } })

/** Ask for what a query reads and may not yet. True when everything is allowed. */
export async function askAccess(wb: Workbook, sources: string[], what: string): Promise<boolean> {
  await accessReady(wb)
  const no = sources.filter((s) => !may(wb, s))
  if (!no.length) return true
  const b = await useUi.getState().showMessage('Mythra Ledger', `${what} reads:\n\n${no.map(sourceText).join('\n')}\n\nAllow it only if you trust where this workbook comes from. The choice is remembered for this file.`, ['Allow', 'Cancel'])
  if (b !== 'Allow' || !current(wb)) return false
  await allow(wb, no)
  return true
}

/** The message for a failed query, which can come from one it uses. */
export function failure(queries: readonly QueryDef[], id: string, e: unknown): string {
  const other = (e as { query?: string })?.query
  return other && other !== id ? `${queries.find((q) => q.id === other)?.name ?? 'Another query'}: ${errorText(e)}` : errorText(e)
}

/**
 * Refresh the tables of these queries, one after the other. Each table is one undo step. Resolves to
 * the names of those that failed; problems are shown in the pane.
 */
export async function refreshQueries(wb: Workbook, ids: string[], opts?: core.CmdOpts): Promise<{ done: number; failed: string[]; cancelled: boolean }> {
  const out = { done: 0, failed: [] as string[], cancelled: false }
  const mine = ids.filter((id) => !useQueries.getState().running[id])
  for (const id of mine) { set(id, { step: 0, of: 0 }); setError(id, null) }
  const before = turn
  const run = (async () => {
    await before.catch(() => undefined)
    const own = new QuerySession(wb)
    session = own
    own.onStep = (query, step, of) => { const r = useQueries.getState().running; const at = r[query] ? query : mine.find((id) => r[id]); if (at) set(at, { step, of }) }
    try {
      for (const id of mine) {
        if (!current(wb)) break
        const queries = queriesOf(wb), q = queries.find((x) => x.id === id)
        if (!q) { set(id, null); continue }
        if (!useQueries.getState().running[id]) { out.cancelled = true; continue }
        triedOf(wb).set(id, Date.now())
        try {
          const r = await own.run(queries, id)
          if (!current(wb)) break
          set(id, { step: q.steps.length, of: q.steps.length, writing: true })
          // Not while a cell is being typed: the write would move it.
          await quiet()
          if (core.queryTable(wb, q)) await docCall(wb, 'cmd', 'loadQuery', core.loadQuery, [id, { columns: r.columns, rows: r.rows }, undefined, opts])
          else await docCall(wb, 'cmd', 'noteRun', core.noteRun, [id, { at: Date.now(), rows: r.total, errors: r.errors }])
          out.done++
        } catch (e) {
          if (e instanceof Cancelled) { out.cancelled = true; break }
          setError(id, failure(queries, id, e))
          out.failed.push(q.name)
        } finally { set(id, null) }
      }
    } finally {
      own.close()
      if (session === own) session = null
      for (const id of mine) set(id, null)
    }
  })()
  turn = run
  await run
  return out
}
const quiet = (): Promise<void> => (useUi.getState().editing ? new Promise((ok) => { const off = useUi.subscribe((s) => { if (!s.editing) { off(); ok() } }) }) : Promise.resolve())

export function cancelRefresh(): void {
  useQueries.setState({ running: {} })
  session?.close()
}

/** Refresh by hand: asks for what is not allowed yet, and says what went wrong. */
export async function refreshByHand(ids: string[]): Promise<void> {
  const wb = useDoc.getState().workbook, queries = queriesOf(wb)
  const list = ids.filter((id) => !queries.find((q) => q.id === id)?.excel?.why)
  if (!list.length) return
  const name = list.length === 1 ? `The query “${queries.find((q) => q.id === list[0])?.name}”` : 'Refreshing these queries'
  if (!await askAccess(wb, outsideOf(queries, list), name)) return
  useUi.getState().set({ status: list.length === 1 ? 'Refreshing…' : `Refreshing ${list.length} queries…` })
  const r = await refreshQueries(wb, list)
  if (!current(wb)) return
  if (r.failed.length) {
    useQueries.setState({ pane: true })
    void useUi.getState().showMessage('Mythra Ledger', `${r.failed.length === 1 ? `“${r.failed[0]}” could not be refreshed.` : `${r.failed.length} queries could not be refreshed: ${r.failed.join(', ')}.`}\n\n${Object.entries(useQueries.getState().errors).filter(([id]) => list.includes(id)).map(([, m]) => m).slice(0, 5).join('\n')}`)
  }
  useUi.getState().set({ status: r.cancelled ? 'The refresh was cancelled' : `Refreshed ${r.done} ${r.done === 1 ? 'query' : 'queries'}` })
}
/** Queries whose result is in the workbook. */
export const loadedQueries = (wb: Workbook): QueryDef[] => queriesOf(wb).filter((q) => core.queryTable(wb, q) && !q.excel?.why)

/** Run a query and put its result on a sheet. */
export async function loadTo(id: string, target: core.LoadTarget): Promise<core.Loaded> {
  const wb = useDoc.getState().workbook, queries = queriesOf(wb), s = new QuerySession(wb)
  set(id, { step: 0, of: 0 })
  setError(id, null)
  session ??= s
  try {
    s.onStep = (_q, step, of) => set(id, { step, of })
    const r = await s.run(queries, id)
    if (!current(wb)) throw new Cancelled()
    const at = await docCall(wb, 'cmd', 'loadQuery', core.loadQuery, [id, { columns: r.columns, rows: r.rows }, target])
    triedOf(wb).set(id, Date.now())
    showSheet(at.sheetId, { start: at.range.start, end: at.range.start })
    useUi.getState().set({ status: core.loadedText(at) })
    return at
  } catch (e) {
    if (!(e instanceof Cancelled)) setError(id, failure(queries, id, e))
    throw e
  } finally { s.close(); if (session === s) session = null; set(id, null) }
}

/** It was just calculated: the next refresh by itself counts from now. */
export function refreshed(wb: Workbook, id: string): void { triedOf(wb).set(id, Date.now()); setError(id, null) }

/** A query of an Excel file that cannot be calculated here. */
const readOnly = (q: QueryDef): boolean => !!q.excel?.why

/** `wb` was opened and is complete (./links.ts): what refreshes by itself does so, once it is allowed to. */
export async function openQueries(wb: Workbook): Promise<void> {
  const auto = queriesOf(wb).filter((q) => (q.refreshOnOpen || q.every) && !readOnly(q))
  if (!auto.length) return
  await accessReady(wb)
  if (!current(wb) || !want(wb, outsideOf(queriesOf(wb), auto.map((q) => q.id)))) return
  const now = auto.filter((q) => q.refreshOnOpen && !triedOf(wb).has(q.id))
  if (now.length) await refreshQueries(wb, now.map((q) => q.id))
}

const EVERY = 15_000
function tick(): void {
  const wb = useDoc.getState().workbook, now = Date.now(), at = triedOf(wb)
  const due = queriesOf(wb).filter((q) => {
    if (!q.every || readOnly(q)) return false
    if (!at.has(q.id)) at.set(q.id, now)
    return now - at.get(q.id)! >= q.every * 60_000 && allowedAll(wb, outsideOf(queriesOf(wb), [q.id]))
  })
  if (due.length && !useUi.getState().editing) void refreshQueries(wb, due.map((q) => q.id)).catch((e) => console.error('Could not refresh the queries:', e))
}

asksFor((wb) => outsideOf(queriesOf(wb), queriesOf(wb).map((q) => q.id)).flatMap((s) => (s.startsWith('web:') ? [s, s.replace(/^web:/, 'local:')] : [s])))

/** Connections of the opened file that belong to no query. */
export const connectionsOf = async (wb: Workbook): Promise<FileConnection[]> => { const host = hostFor(wb); return host ? host.query('fileConnections', undefined) : fileConnections(wb) }

/** Install once. */
export function installQueries(): () => void {
  const timer = setInterval(tick, EVERY)
  const offDoc = useDoc.subscribe((s, prev) => { if (s.workbook !== prev.workbook && queriesOf(s.workbook) !== queriesOf(prev.workbook)) { session?.close(); useQueries.setState({ running: {}, errors: {} }) } })
  const offAllowed = onAllowed(() => { const wb = useDoc.getState().workbook; void openQueries(wb).catch((e) => console.error('Could not refresh the queries:', e)) })
  // A query that is gone asks for nothing any more.
  let seen: readonly QueryDef[] | undefined
  const offChange = onDocChange((_cs, wb) => { if (current(wb) && wb.props.queries !== seen) { seen = wb.props.queries; reviewWanted(wb) } })
  return () => { clearInterval(timer); offDoc(); offAllowed(); offChange(); session?.close() }
}
