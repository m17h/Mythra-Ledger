/**
 * What the open document may read outside itself. Nothing it asks for is read before the user has
 * allowed it: with Enable Content in the message bar, by choosing a file, or by typing the address
 * into a formula themselves. The main process keeps the list too and refuses everything else
 * (src/main/data/grants.ts); it remembers it per file, as Excel's trusted documents.
 *
 * Only the user's own actions call `allow`. What Claude's tools or an opened file bring in can only
 * `want` something, which shows it in the message bar.
 */
import { create } from 'zustand'
import type { Workbook } from '@core/model/workbook'
import { covered, parseSource } from '../../../shared/dataSources'
import { useDoc } from '../state/doc'

interface AccessState {
  /** Sources the document asks for that are not allowed. */
  blocked: string[]
  /** The bar was closed: it comes back when something new is asked for. */
  hidden: boolean
}
export const useAccess = create<AccessState>(() => ({ blocked: [], hidden: false }))

interface Grant { doc: string; sources: Set<string>; ready: Promise<void> }
const grants = new WeakMap<Workbook, Grant>()
const listeners = new Set<(sources: string[]) => void>()

export const dataApi = () => (typeof window === 'undefined' ? undefined : window.api?.data)

/** The document shown now is `wb`, from `path`. Resolves once it is known what it may read. */
export function openAccess(wb: Workbook, path: string | null): Promise<void> {
  const known = grants.get(wb)
  const g: Grant = { doc: known?.doc ?? crypto.randomUUID(), sources: known?.sources ?? new Set(), ready: Promise.resolve() }
  grants.set(wb, g)
  useAccess.setState({ blocked: [], hidden: false })
  const api = dataApi()
  if (api) g.ready = (async () => {
    for (const s of await api.document(g.doc, path)) g.sources.add(s)
    // The document was here before (a cancelled open): main has forgotten what it was allowed.
    if (known?.sources.size) await api.allow(g.doc, null, [...g.sources])
  })().catch((e) => console.error('Could not read what this document may use:', e))
  return g.ready
}

/** `to` takes the place of `from` in the window with the same contents. */
export function carryAccess(from: Workbook, to: Workbook): void {
  const g = grants.get(from)
  if (g && from !== to) grants.set(to, g)
}

export const accessReady = (wb: Workbook): Promise<void> => grants.get(wb)?.ready ?? openAccess(wb, useDoc.getState().filePath)

export const may = (wb: Workbook, source: string): boolean => covered(grants.get(wb)?.sources ?? [], source)

/** The user allows this, by what they did. */
export async function allow(wb: Workbook, sources: string[]): Promise<void> {
  const next = sources.filter((s) => parseSource(s) && !may(wb, s))
  if (!next.length) return
  await accessReady(wb)
  const g = grants.get(wb)!
  await dataApi()?.allow(g.doc, useDoc.getState().workbook === wb ? useDoc.getState().filePath : null, next)
  for (const s of next) g.sources.add(s)
  if (useDoc.getState().workbook !== wb) return
  useAccess.setState((s) => ({ blocked: s.blocked.filter((b) => !may(wb, b)) }))
  for (const l of listeners) l(next)
}

/** The document asks for sources: true when it may read all of them, otherwise the bar shows what it may not. */
export function want(wb: Workbook, sources: string[]): boolean {
  const no = sources.filter((s) => !may(wb, s))
  if (!no.length) return true
  if (useDoc.getState().workbook === wb) useAccess.setState((s) => {
    const more = no.filter((x) => !s.blocked.includes(x))
    return more.length ? { blocked: [...s.blocked, ...more], hidden: false } : s
  })
  return false
}
const askers: ((wb: Workbook) => Iterable<string>)[] = []
/** What a part of the app (links, queries, web functions) would read for a document. */
export const asksFor = (fn: (wb: Workbook) => Iterable<string>): void => { askers.push(fn) }
/** The document changed: it no longer asks for what nothing in it uses (its links were broken, a query deleted). */
export function reviewWanted(wb: Workbook): void {
  if (useDoc.getState().workbook !== wb || !useAccess.getState().blocked.length) return
  const used = new Set(askers.flatMap((fn) => [...fn(wb)]))
  useAccess.setState((s) => (s.blocked.every((b) => used.has(b)) ? s : { blocked: s.blocked.filter((b) => used.has(b)) }))
}

/** Enable Content. */
export const enableContent = (): Promise<void> => allow(useDoc.getState().workbook, useAccess.getState().blocked)

/** Called with what was just allowed. */
export function onAllowed(cb: (sources: string[]) => void): () => void {
  listeners.add(cb)
  return () => { listeners.delete(cb) }
}

/** The document was saved: what it may read is remembered for the file. */
export function rememberAccess(wb: Workbook, path: string): void {
  const g = grants.get(wb)
  if (g?.sources.size) void g.ready.then(() => dataApi()?.allow(g.doc, path, [])).catch((e) => console.error('Could not remember what this document may use:', e))
}
