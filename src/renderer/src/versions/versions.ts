/**
 * Version history in the window: the versions main keeps of the file (src/main/versions), comparing
 * them, and taking things back. Restoring never touches the file: what the window showed becomes a
 * version first, and the older contents are unsaved until the user saves.
 */
import { create } from 'zustand'
import { clockText, countText, momentText } from '@core/format'
import { colToLetters } from '@core/model/address'
import type { Workbook } from '@core/model/workbook'
import type { BookDiff } from '@core/versions'
import { cachedValuesTrusted, exportXlsx, importXlsx } from '@core/io/xlsx'
import { setLoadHint } from '@core/engine'
import { userRegion } from '@core/locale/region'
import type { VersionInfo, VersionList, VersionSummary } from '../../../shared/versions'
import { stripExtension, WORKBOOK, workbookFormat } from '../../../shared/fileTypes'
import { documentOpened } from '../data/links'
import { nameFromTemplate, noteOpened } from '../files/fidelity'
import { isForeign } from '../files/foreign'
import { blockIfLoading } from '../files/loadingState'
import { isEncrypted, lockArg, setLock, unlock } from '../files/lock'
import { isReadOnly, openReadOnly } from '../files/readOnly'
import { hostFor } from '../host/current'
import { docOp, docQuery } from '../host/route'
import { openInHost } from '../host/session'
import type { PickedCells } from '../host/versionOps'
import { needsFreshCopy } from '../recovery/autorecover'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { stayHere } from '../windows/fileWindows'
import { useViews } from '../windows/state'
import { createWorker } from '../workers/isolation'
import type { DiffReply, DiffRequest } from './diffWorker'

export type VersionsApi = NonNullable<Window['api']>['versions']
export const versionsApi = (): VersionsApi | undefined => (window as unknown as { api?: { versions?: VersionsApi } }).api?.versions
const api = (): VersionsApi => { const a = versionsApi(); if (!a) throw new Error('Version history is not available here.'); return a }

interface VersionState { path: string | null; list: VersionList | null; error: string | null }
export const useVersions = create<VersionState>(() => ({ path: null, list: null, error: null }))

/** The file whose versions belong to the document shown. */
export function versionPath(): string | null {
  const s = useDoc.getState()
  return s.filePath && WORKBOOK.test(s.filePath) && !isForeign(s.workbook) ? s.filePath : null
}
export async function loadVersions(): Promise<VersionList | null> {
  const path = versionPath()
  if (!path) { useVersions.setState({ path: null, list: null, error: null }); return null }
  if (useVersions.getState().path !== path) useVersions.setState({ path, list: null, error: null })
  try {
    const list = await api().list(path)
    if (versionPath() === path) useVersions.setState({ path, list, error: null })
    return list
  } catch (e) {
    if (versionPath() === path) useVersions.setState({ path, error: e instanceof Error ? e.message : String(e) })
    return null
  }
}

export function when(ms: number, now = Date.now()): string {
  const d = new Date(ms), time = clockText(d)
  const day = new Date(now).toDateString() === d.toDateString() ? 'Today' : new Date(now - 86_400_000).toDateString() === d.toDateString() ? 'Yesterday' : momentText(d, false)
  return `${day}, ${time}`
}
export const titleOf = (v: VersionInfo): string => v.name ?? when(v.savedAt)
const count = (n: number, one: string): string => `${countText(n)} ${n === 1 ? one : `${one}s`}`
export function summaryText(s: VersionSummary): string {
  if (s.against === null) return 'The oldest version'
  const parts = [...(s.cells ? [`${count(s.cells, 'cell')} changed`] : []), ...linesText(s), ...(s.other ? [count(s.other, 'other change')] : [])]
  if (!s.sheets.length) return parts.length ? parts.join(', ') : 'No changes'
  const names = s.sheets.map((x) => (x.change === 'changed' ? x.name : `${x.name} ${x.change}`)).join(', ')
  return `${parts.length ? `${parts.join(', ')}: ` : ''}${names}${s.more ? ` and ${count(s.more, 'more sheet')}` : ''}`
}
/** "5", "5–8", "C": lines as the headings show them, the inserted ones now and the deleted ones then. */
export function lineRange(l: { axis: 'row' | 'col'; at: number; count: number }): string {
  const name = (i: number) => (l.axis === 'row' ? String(i + 1) : colToLetters(i))
  return l.count === 1 ? name(l.at) : `${name(l.at)}–${name(l.at + l.count - 1)}`
}
/** "1 row inserted", "2 columns deleted". */
export const linesText = (d: Pick<VersionSummary, 'inserted' | 'deleted'>): string[] => ([['inserted', d.inserted], ['deleted', d.deleted]] as const).flatMap(([what, n]) => [...(n?.rows ? [`${count(n.rows, 'row')} ${what}`] : []), ...(n?.cols ? [`${count(n.cols, 'column')} ${what}`] : [])])
const total = (list: { rows: number; cols: number }[]) => list.reduce((t, l) => ({ rows: t.rows + l.rows, cols: t.cols + l.cols }), { rows: 0, cols: 0 })
export const inAll = (d: BookDiff) => ({ inserted: total(d.sheets.map((s) => s.inserted)), deleted: total(d.sheets.map((s) => s.deleted)), other: d.names.length + d.other.length + d.sheets.reduce((t, s) => t + s.other.length, 0) })
export const summaryOf = (d: BookDiff, against: string): VersionSummary => ({ against, cells: d.cells, sheets: d.sheets.slice(0, 12).map(({ name, change, cells }) => ({ name, change, cells })), ...(d.sheets.length > 12 ? { more: d.sheets.length - 12 } : {}), ...inAll(d) })

/** What two stored files differ in. */
async function diffFiles(older: Uint8Array, newer: Uint8Array, limit: number): Promise<BookDiff> {
  if (typeof Worker === 'undefined') {
    const [{ compareBooks }, { readBook }] = await Promise.all([import('@core/versions'), import('../host/versionOps')])
    return compareBooks(await readBook(older), await readBook(newer), limit)
  }
  const worker = createWorker(() => new Worker(new URL('./diffWorker.ts', import.meta.url), { type: 'module' }))
  try {
    return await new Promise((resolve, reject) => {
      worker.onmessage = (e: MessageEvent<DiffReply>) => ('error' in e.data ? reject(new Error(e.data.error)) : resolve(e.data.done))
      worker.onerror = (e) => reject(new Error(e.message || 'The versions could not be compared.'))
      worker.postMessage({ older, newer, limit, region: userRegion() } satisfies DiffRequest)
    })
  } finally { worker.terminate() }
}

/** Larger files are compared only when the user asks. */
export const COMPARE_BYTES = 20 * 1024 * 1024
/** Says of each version what changed, one after the other, while `on()`. Main remembers it. */
export async function summarise(on: () => boolean): Promise<void> {
  const { path, list } = useVersions.getState()
  if (!path || !list) return
  for (const [i, v] of list.versions.entries()) {
    const older = list.versions[i + 1]
    if (v.summary || v.encrypted || older?.encrypted || v.size > COMPARE_BYTES || (older && older.size > COMPARE_BYTES)) continue
    if (!on() || useVersions.getState().path !== path) return
    try {
      const summary: VersionSummary = older ? summaryOf(await diffFiles((await api().read(path, older.id)).bytes, (await api().read(path, v.id)).bytes, 0), older.id) : { against: null, cells: 0, sheets: [] }
      useVersions.setState((s) => (s.path === path && s.list ? { list: { ...s.list, versions: s.list.versions.map((x) => (x.id === v.id ? { ...x, summary } : x)) } } : s))
      await api().update(path, v.id, { summary })
    } catch (e) { console.warn('A version could not be compared', e) }
  }
}

/** Contents of a version, readable. Null: the user did not give the password. */
async function readVersion(path: string, v: VersionInfo): Promise<{ bytes: Uint8Array; lock?: string } | null> {
  const { bytes } = await api().read(path, v.id, ...lockArg(useDoc.getState().workbook))
  return unlock(bytes, `${path.split(/[\\/]/).at(-1)} (${when(v.savedAt)})`)
}

/** The bytes of what the window shows. */
async function currentBytes(wb: Workbook, path: string): Promise<Uint8Array> {
  const format = workbookFormat(path), host = hostFor(wb)
  return host ? host.query<Uint8Array>('exportXlsx', { format }, undefined, host.epoch) : exportXlsx(wb, { format })
}
/** The other windows of the workbook, whose typing belongs to it too. False: one of them needs an answer first. */
const othersDone = async (): Promise<boolean> => useViews.getState().count < 2 || await (window as { api?: Window['api'] }).api?.views?.finishOthers() !== false
const UNFINISHED = 'Another window of this workbook has a cell that cannot be finished as it is typed. Finish it there first.'
/** Make a version of what the window shows now, saved or not. */
export async function keepNow(name?: string): Promise<VersionInfo> {
  if (!await othersDone()) throw new Error(UNFINISHED)
  const path = versionPath(), { workbook: wb, dirty } = useDoc.getState()
  if (!path) throw new Error('Save this workbook first. Versions are kept of saved workbooks.')
  const v = await api().add(path, dirty ? await currentBytes(wb, path) : null, name ? { name } : {}, ...lockArg(wb))
  await loadVersions()
  return v
}

/** The version that is open beside the document for comparing and taking from. */
let opened: { wb: Workbook; key: string; encrypted: boolean } | null = null
let serial = 0
async function beside(v: VersionInfo): Promise<string | null> {
  const wb = useDoc.getState().workbook, path = versionPath()
  if (opened?.wb === wb && opened.key.startsWith(`${v.id}#`)) return opened.key
  if (!path) return null
  const file = await readVersion(path, v)
  if (!file || useDoc.getState().workbook !== wb) return null
  if (file.lock) window.api.security.release(file.lock)
  const key = `${v.id}#${++serial}`
  await docQuery('versionOpen', { key, bytes: file.bytes })
  opened = { wb, key, encrypted: !!v.encrypted }
  return key
}
/** Forget it: it takes memory. */
export function closeBeside(): void {
  if (opened && useDoc.getState().workbook === opened.wb) void docQuery('versionClose')
  opened = null
}
export const CHANGES_LISTED = 2000
/** What is different in the workbook now. Null: no password was given. `plain`: texts in the US form, for Claude. */
export async function compareWithNow(v: VersionInfo, limit = CHANGES_LISTED, plain = false): Promise<{ diff: BookDiff; sheets: string[] } | null> {
  const key = await beside(v)
  if (key === null) return null
  try { return { diff: await docQuery<BookDiff>('versionCompare', { key, limit, plain }), sheets: await docQuery<string[]>('versionSheets', key) } } catch (e) {
    // Another version was chosen meanwhile, and took its place.
    if (opened?.key !== key) return null
    throw e
  }
}
/** What changed in this version since the one before it. */
export async function compareWithOlder(v: VersionInfo, older: VersionInfo, limit = CHANGES_LISTED): Promise<BookDiff | null> {
  const path = versionPath(), a = path && await readVersion(path, older), b = a && await readVersion(path!, v)
  if (!a || !b) return null
  for (const f of [a, b]) if (f.lock) window.api.security.release(f.lock)
  return diffFiles(a.bytes, b.bytes, limit)
}

/** Something of a protected version is about to go into a workbook that anyone can read. */
async function mayTake(): Promise<boolean> {
  if (!opened?.encrypted || isEncrypted(useDoc.getState().workbook)) return true
  return await useUi.getState().showMessage('Restore from an encrypted version?', 'This version is encrypted with a password, but the workbook is not any more: anyone who gets the file can read what you restore.', ['Restore', 'Cancel']) === 'Restore'
}
export async function takeSheet(v: VersionInfo, name: string): Promise<boolean> {
  const key = await beside(v)
  if (!key || blockIfLoading() || !await mayTake()) return false
  const r = (await docOp('versionSheet', { key, name })).value as { sheetId: string; added: boolean; missing: string[] }
  if (useDoc.getState().workbook.getSheet(r.sheetId)) useDoc.getState().setActiveSheet(r.sheetId)
  useUi.getState().set({ status: r.missing.length ? `“${name}” was restored. Its formulas read ${r.missing.map((x) => `“${x}”`).join(', ')}, which is not there any more.` : `“${name}” was restored. Undo takes it back.` })
  return true
}
export async function takeCells(v: VersionInfo, picked: PickedCells[]): Promise<boolean> {
  const key = await beside(v)
  if (!key || blockIfLoading() || !await mayTake()) return false
  const n = (await docOp('versionCells', { key, picked })).value as number
  useUi.getState().set({ status: `${count(n, 'cell')} restored. Undo takes it back.` })
  return true
}

/** The whole workbook as it was. False: not done, and nothing changed. */
export async function restoreVersion(v: VersionInfo): Promise<boolean> {
  const path = versionPath(), before = useDoc.getState().workbook, ui = useUi.getState()
  if (!path || blockIfLoading()) return false
  // Outside the try below: this must not be something one goes on without.
  if (!await othersDone()) throw new Error(UNFINISHED)
  const file = await readVersion(path, v)
  if (!file) return false
  try { await keepNow() } catch (e) {
    const b = await ui.showMessage('Restore this version?', `The workbook as it is now could not be kept as a version: ${e instanceof Error ? e.message : String(e)}\n\nIf you go on, changes that are not saved are lost. The file itself changes only when you save.`, ['Restore Anyway', 'Cancel'])
    if (b !== 'Restore Anyway') return false
  }
  const now = useDoc.getState()
  if (now.workbook !== before) return false
  // What is encrypted stays so, with the password the workbook has now.
  const current = lockArg(before)[0], lock = current ?? file.lock, readOnly = isReadOnly(before)
  if (current && file.lock) window.api.security.release(file.lock)
  closeBeside()
  const stay = stayHere()
  const wb = await show(file.bytes, path.split(/[\\/]/).at(-1)!, path, lock)
  if (!wb) return false
  stay(wb)
  if (readOnly) openReadOnly(wb)
  documentOpened(wb, path)
  useUi.getState().set({ status: `Restored the version of ${when(v.savedAt)}. Save to keep it.` })
  void loadVersions()
  return true
}

/** Ask, then restore: the workbook, or one sheet of it. `claude`: it was Claude who proposed it. */
export async function askRestore(v: VersionInfo, o: { sheet?: string; claude?: boolean } = {}): Promise<boolean> {
  const by = o.claude ? 'Claude proposes this. ' : '', from = `the version ${v.name ? `“${v.name}” ` : ''}of ${when(v.savedAt)}`
  const b = await useUi.getState().showMessage(o.sheet === undefined ? 'Restore this version?' : `Restore the sheet “${o.sheet}”?`, o.sheet === undefined
    ? `${by}The workbook will show the contents of ${from}. What it shows now${useDoc.getState().dirty ? ', with the changes that are not saved,' : ''} is kept as a version first. The file changes only when you save.${useViews.getState().count > 1 ? ' The other windows of this workbook will close.' : ''}`
    : `${by}The sheet will be as in ${from}. Undo takes it back.`, ['Restore', 'Cancel'])
  return b === 'Restore' && (o.sheet === undefined ? restoreVersion(v) : takeSheet(v, o.sheet))
}

/** Show a file's contents as an unsaved document. */
async function show(bytes: Uint8Array, name: string, path: string | null, lock: string | undefined): Promise<Workbook | null> {
  if (hostFor(useDoc.getState().workbook)) {
    if (!await openInHost('xlsx', bytes, { name, filePath: path ?? '' })) return null
    const view = useDoc.getState().workbook
    setLock(view, lock)
    useDoc.getState().setWorkbook(view, path, { unsaved: path !== null })
    if (path) needsFreshCopy(view)
    void noteOpened(view)
    return view
  }
  const wb = await importXlsx(bytes)
  if (cachedValuesTrusted(wb)) setLoadHint(wb, { trustCachedValues: true })
  setLock(wb, lock)
  useDoc.getState().setWorkbook(wb, path, { unsaved: path !== null })
  if (path) needsFreshCopy(wb)
  void noteOpened(wb)
  return wb
}

/** This window was opened to look at a version: read-only, without a file of its own. */
export async function openPending(): Promise<boolean> {
  const p = await versionsApi()?.pending()
  if (!p) return false
  const name = `${stripExtension(p.title)} (${when(p.info.savedAt)})`, file = await unlock(p.bytes, name)
  if (!file) { window.api.app.close(); return true }
  const wb = await show(file.bytes, name, null, file.lock)
  if (!wb) return true
  nameFromTemplate(wb, name.replace(/[\\/:*?"<>|]/g, '.'), '')
  openReadOnly(wb)
  documentOpened(wb, null)
  useUi.getState().set({ notice: { text: 'You are looking at an older version. It is read-only: copy what you need, or save it under another name.' } })
  return true
}
