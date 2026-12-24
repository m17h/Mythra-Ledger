/**
 * Data > Get Data: from choosing a source to a loaded table. The windows themselves are
 * ./Navigator.tsx (what to take out of a file) and ./QueryEditor.tsx (the steps).
 */
import { create } from 'zustand'
import * as core from '@core/commands'
import { QueryError, type QueryDef, type QuerySource, type Step } from '@core/query'
import { quoteSheetName, formatRange } from '@core/model/address'
import { tableAt } from '@core/model/tables'
import type { Workbook } from '@core/model/workbook'
import { fileSource, folderSource, webSource, webHost } from '../../../shared/dataSources'
import { errorText } from '../audit/parts'
import { focusGrid } from '../grid/controller'
import { docCall } from '../host/route'
import { useDoc } from '../state/doc'
import { selectedSheet } from '../state/selectors'
import { useUi } from '../state/ui'
import { showSheet } from '../whatif/parts'
import { allow, dataApi } from './access'
import { askAccess, failure, queriesOf, refreshed, useQueries } from './queries'
import { Cancelled, outsideOf, QuerySession } from './queryRun'
import type { Outside, Preview } from './queryServe'
import { got } from './readBook'

/** A query being made or changed. */
export interface Draft { id: string; isNew: boolean; name: string; description?: string; source: QuerySource; steps: Step[] }
export type View =
  | { kind: 'navigator'; source: Outside; name: string }
  | { kind: 'editor'; draft: Draft; ask?: 'append' | 'join' }
export const useGetData = create<{ view: View | null }>(() => ({ view: null }))

let session: QuerySession | null = null, home: Workbook | null = null
/** The session of the window that is open: what it has read stays read until it closes. */
export function currentSession(): QuerySession {
  const wb = useDoc.getState().workbook
  if (!session || session.stopped || home !== wb) { session?.close(); session = new QuerySession(wb); home = wb }
  return session
}
/** Stop what is being calculated for the preview. */
export const stopSession = (): void => { session?.close(); session = null }
export function openView(view: View): void { useUi.getState().closeDialog(); useGetData.setState({ view }) }
export function closeView(): void {
  useGetData.setState({ view: null })
  stopSession()
  setTimeout(() => { if (!useUi.getState().dialog && !useGetData.getState().view) focusGrid() }, 0)
}
// Another workbook in the window: its queries are not these.
useDoc.subscribe((s, prev) => { if (s.workbook !== prev.workbook && home && s.workbook !== home && useGetData.getState().view) closeView() })

const stem = (path: string): string => (path.replace(/[\\/]+$/, '').split(/[\\/]/).pop() ?? path).replace(/\.[^.]+$/, '')
export const NEW_ID = 'new query'
export const newDraft = (wb: Workbook, name: string, source: QuerySource, steps: Step[] = []): Draft => ({ id: NEW_ID, isNew: true, name: core.uniqueQueryName(wb, name), source, steps })
/** The queries of the workbook with the draft among them. */
export function withDraft(wb: Workbook, d: Draft): QueryDef[] {
  const old = queriesOf(wb).find((q) => q.id === d.id), { isNew: _n, ...def } = d
  return [...queriesOf(wb).filter((q) => q !== old), { ...(old ? { load: old.load } : { load: {} }), ...def }]
}

// ----- sources ------------------------------------------------------------------

/** Data > From Text/CSV, From Workbook, From JSON, From SQLite Database. */
export async function fromFile(kind: 'text' | 'workbook' | 'json' | 'sqlite'): Promise<void> {
  const wb = useDoc.getState().workbook, path = await dataApi()?.pick(kind)
  if (!path || useDoc.getState().workbook !== wb) return
  await allow(wb, [fileSource(path)])
  const source: Outside = kind === 'sqlite' ? { kind: 'sqlite', path, table: '' } : { kind: 'file', path, content: { as: kind === 'text' ? 'csv' : kind === 'json' ? 'json' : 'excel' } }
  openView({ kind: 'navigator', source, name: stem(path) })
}

/** Data > From Folder: the files with the commonest ending, one below the other. */
export async function fromFolder(): Promise<void> {
  const wb = useDoc.getState().workbook, path = await dataApi()?.pick('folder')
  if (!path || useDoc.getState().workbook !== wb) return
  await allow(wb, [folderSource(path)])
  const { files } = await got(dataApi()?.folder(crypto.randomUUID(), path))
  const top = path.replace(/[\\/]+$/, '').toLowerCase(), count = new Map<string, number>()
  for (const f of files) if (f.folder.replace(/[\\/]+$/, '').toLowerCase() === top) { const e = /\.(csv|tsv|txt|xlsx|xlsm|xls|xlsb|ods|json|html?)$/i.exec(f.name)?.[0].toLowerCase(); if (e && !/^(?:~\$|\.)/.test(f.name)) count.set(e, (count.get(e) ?? 0) + 1) }
  const best = [...count].sort((a, b) => b[1] - a[1])[0]
  if (!best) throw new Error('The folder has no text files, workbooks, JSON files or web pages. Files in folders below it are not looked at.')
  openView({ kind: 'navigator', source: { kind: 'folder', path, pattern: `*${best[0]}`, content: { as: 'csv' } }, name: stem(`${path}.x`) })
}

/** Data > From Web, once the address was typed. */
export async function fromAddress(text: string): Promise<void> {
  const wb = useDoc.getState().workbook, url = /^[a-z][a-z\d+.-]*:/i.test(text.trim()) ? text.trim() : `https://${text.trim()}`, host = webHost(url)
  if (!host) throw new Error('Type an address that begins with http:// or https://.')
  if (new URL(url).username || new URL(url).password) throw new Error('An address with a user name or password in it is not used: it would be saved in the workbook for everyone to read.')
  // Typed by the user, so a server on their own network is meant too.
  await allow(wb, [webSource(url)!, `local:${host}`])
  openView({ kind: 'navigator', source: { kind: 'web', url, content: { as: 'csv' } }, name: stem(new URL(url).pathname) || host })
}

/** Data > From Table/Range. A plain range is made a table first, as Excel does. */
export function fromTable(): void {
  const s = useDoc.getState(), sheet = selectedSheet(s), a = s.selection.active, t = tableAt(sheet, a.row, a.col)
  if (!t) return useUi.getState().openDialog({ type: 'queryRange' })
  const q = core.queryOfTable(s.workbook, t.id)
  // The table of a query: a new query that goes on from it.
  if (q) void startEditor(newDraft(s.workbook, q.name, { kind: 'query', id: q.id }))
  else void openOwn(t.name)
}
export async function openOwn(ref: string): Promise<void> {
  const wb = useDoc.getState().workbook, source: Outside = { kind: 'workbook', ref }
  const { steps } = await currentSession().first(source, true)
  openView({ kind: 'editor', draft: newDraft(wb, ref.replace(/^.*!/, ''), source, steps) })
}
/** A selection as the box of the range dialog shows it. */
export function selectedRef(): string {
  const s = useDoc.getState(), sheet = selectedSheet(s), r = s.selection.ranges[0], u = sheet.usedRange()
  const one = r.start.row === r.end.row && r.start.col === r.end.col
  const clip = one || !u ? r : { start: r.start, end: { row: Math.min(r.end.row, Math.max(r.start.row, u.end.row)), col: Math.min(r.end.col, Math.max(r.start.col, u.end.col)) } }
  return `${quoteSheetName(sheet.name)}!${formatRange(clip)}`
}

/** Open the editor. What the query reads has to be allowed first. */
export async function startEditor(draft: Draft, ask?: 'append' | 'join'): Promise<void> {
  const wb = useDoc.getState().workbook
  await askAccess(wb, outsideOf(withDraft(wb, draft), [draft.id]), `The query “${draft.name}”`)
  if (useDoc.getState().workbook === wb) openView({ kind: 'editor', draft, ask })
}
export function editQuery(id: string): void {
  const q = queriesOf(useDoc.getState().workbook).find((x) => x.id === id)
  if (!q) return
  if (q.excel?.why) return useUi.getState().openDialog({ type: 'queryText', id })
  void startEditor({ id: q.id, isNew: false, name: q.name, ...(q.description ? { description: q.description } : {}), source: q.source, steps: q.steps })
}
/** Queries that can be calculated here. */
export const usable = (wb: Workbook): QueryDef[] => queriesOf(wb).filter((q) => !q.excel?.why)
/** Append or merge queries as a new one. */
export function combineQueries(ask: 'append' | 'join', id?: string): void {
  const wb = useDoc.getState().workbook, first = id ?? usable(wb)[0]?.id
  if (first) void startEditor(newDraft(wb, ask === 'append' ? 'Append1' : 'Merge1', { kind: 'query', id: first }), ask)
}

// ----- keeping what was made --------------------------------------------------------

const plain = (d: Draft): Parameters<typeof core.saveQuery>[1] => ({ ...(d.isNew ? {} : { id: d.id }), name: d.name, ...(d.description ? { description: d.description } : {}), source: d.source, steps: d.steps })
/** Keep the rest of the definition (when it refreshes, what Excel wrote). */
function whole(wb: Workbook, d: Draft): Parameters<typeof core.saveQuery>[1] {
  const old = queriesOf(wb).find((q) => q.id === d.id)
  if (!old) return plain(d)
  const { description: _d, load: _l, ...rest } = old
  return { ...rest, ...plain(d) }
}
export const saveDraft = async (wb: Workbook, d: Draft): Promise<string> => docCall(wb, 'cmd', 'saveQuery', core.saveQuery, [whole(wb, d)])

/** Calculate the query and put it on a sheet: its own table when it has one, else `target`. Closes the window. */
export async function finishDraft(d: Draft, target?: core.LoadTarget): Promise<void> {
  const wb = useDoc.getState().workbook, own = currentSession(), queries = withDraft(wb, d), old = queriesOf(wb).find((q) => q.id === d.id)
  const to = old && core.queryTable(wb, old) ? undefined : target
  if (old && !to && !core.queryTable(wb, old)) { await saveDraft(wb, d); return closeView() }
  let r: Preview
  try { r = await own.run(queries, d.id) } catch (e) {
    if (e instanceof Cancelled) throw e
    const b = await useUi.getState().showMessage('Mythra Ledger', `The query could not be calculated:\n\n${failure(queries, d.id, e)}\n\nKeep it without loading it?`, ['Keep Query', 'Go Back'])
    if (b === 'Keep Query') { await saveDraft(wb, d); useQueries.setState({ pane: true }); closeView() }
    return
  }
  const at = await docCall(wb, 'cmd', 'saveAndLoad', core.saveAndLoad, [whole(wb, d), { columns: r.columns, rows: r.rows }, to])
  refreshed(wb, at.id)
  closeView()
  if (to) showSheet(at.sheetId, { start: at.range.start, end: at.range.start })
  if (d.isNew) useQueries.setState({ pane: true })
  useUi.getState().set({ status: core.loadedText(at) })
}
/** Close & Load To: the query is kept first; then the place is chosen. */
export async function finishTo(d: Draft): Promise<void> {
  const wb = useDoc.getState().workbook, id = await saveDraft(wb, d)
  closeView()
  useQueries.setState({ pane: true })
  useUi.getState().openDialog({ type: 'loadQuery', id })
}
export const problemText = (e: unknown): string | null => (e instanceof Cancelled ? null : e instanceof QueryError ? e.message : errorText(e))
