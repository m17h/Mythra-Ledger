/** Links to other workbooks: when their files are read, and what the user is asked before that. */
import { create } from 'zustand'
import * as core from '@core/commands'
import { collectLink, isAbsolutePath, isBookLink, isWebPath, resolvePath, samePath, splitPath, type LinkUse, type WorkbookLink } from '@core/links'
import type { Workbook } from '@core/model/workbook'
import { fileSource, webSource } from '../../../shared/dataSources'
import { hostFor } from '../host/current'
import { docCall } from '../host/route'
import { isDocumentLoading } from '../files/loadingState'
import { onDocChange, useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { accessReady, allow, dataApi, may, asksFor, onAllowed, openAccess, rememberAccess, reviewWanted, want } from './access'
import { onlineOnOpen } from './online'
import { openQueries } from './queries'
import { ReadError, readBook } from './readBook'

/** How the last update of a link went, by the path of its file. */
interface LinkState { status: Record<string, string>; busy: boolean; /** Asked in the message bar: these links can be updated now. */ ask: number[] }
export const useLinks = create<LinkState>(() => ({ status: {}, busy: false, ask: [] }))
export const statusKey = (path: string): string => path.replace(/\\/g, '/').toLowerCase()
const report = (path: string, text: string): void => useLinks.setState((s) => ({ status: { ...s.status, [statusKey(path)]: text } }))

const call = async <T>(wb: Workbook, name: string, fn: (wb: Workbook, ...a: never[]) => T, args: unknown[], read = false): Promise<T> => docCall<T>(wb, 'cmd', name, fn, args, read)
const current = (wb: Workbook): boolean => useDoc.getState().workbook === wb

/** Where the file of a link is, or null while that is not known (a name without a folder). */
export function linkPath(wb: Workbook, l: WorkbookLink): string | null {
  const p = resolvePath(l.path, wb.folder)
  return isAbsolutePath(p) ? p : null
}
export const linkSource = (path: string): string => (isWebPath(path) ? webSource(path) ?? `web:${path}` : fileSource(path))

/** The workbook is in the folder of `path` now, so relative links mean files seen from there. */
export async function placeWorkbook(wb: Workbook, path: string | null): Promise<void> {
  const folder = path ? splitPath(path).dir : null
  if ((folder ?? undefined) === wb.folder && !wb.links.some((l) => l.absolute !== undefined)) return
  const r = await call(wb, 'placeWorkbook', core.placeWorkbook, [folder], true)
  if (hostFor(wb)) { wb.links = r.list; wb.folder = r.folder }
}

export interface UpdateResult { failed: { index: number; path: string; message: string; failure: string }[] }

/**
 * Read the files of these links and take over their values. Only files the user has allowed are
 * read. `join`: belongs to the step just made (a formula was typed).
 */
export async function updateLinks(wb: Workbook, indices: number[], join = false, opts?: core.CmdOpts): Promise<UpdateResult> {
  const out: UpdateResult = { failed: [] }
  useLinks.setState({ busy: true })
  try {
    const uses = await call(wb, 'linkUses', core.linkUses, [], true) as LinkUse[]
    const updates: core.LinkUpdate[] = []
    for (const index of indices) {
      const l = wb.links[index]
      if (!isBookLink(l)) continue
      const path = linkPath(wb, l)
      const no = (failure: string, message: string) => { out.failed.push({ index, path: path ?? l.path, message, failure }); report(path ?? l.path, `Error: ${message}`) }
      if (!path) { no('missing', 'The folder of this workbook is not known.'); continue }
      if (!may(wb, linkSource(path))) { no('refused', 'Not allowed yet.'); continue }
      try {
        const book = await readBook(path)
        if (!book) { no('cancelled', 'No password was given.'); continue }
        const link = collectLink(book, uses[index] ?? { areas: [], names: [] }, l.path)
        updates.push({ index, link })
        const gone = link.sheets.filter((s) => s.missing).map((s) => s.name)
        report(path, gone.length ? `Error: Sheet not found: ${gone.join(', ')}` : 'OK')
      } catch (e) {
        no(e instanceof ReadError ? e.failure : 'failed', e instanceof Error ? e.message : String(e))
      }
    }
    if (updates.length && current(wb) && updates.every((u) => wb.links[u.index]?.path === u.link.path)) await call(wb, 'applyLinks', core.applyLinks, [updates, join, opts])
  } finally { useLinks.setState({ busy: false }) }
  return out
}

/** Links that formulas use, with the file they are in. */
export async function usedLinks(wb: Workbook): Promise<{ index: number; path: string | null; unread: boolean }[]> {
  if (!wb.links.some(isBookLink)) return []
  const list = await call(wb, 'linkList', core.linkList, [], true) as core.LinkInfo[]
  return list.filter((l) => l.used && !l.other).map((l) => ({ index: l.index, path: linkPath(wb, wb.links[l.index]), unread: l.unread }))
}

/** A workbook was opened: ask before anything outside it is read, or update its links when that was settled before. */
export async function linksOnOpen(wb: Workbook): Promise<void> {
  if (!wb.links.length) return
  await accessReady(wb)
  const links = await usedLinks(wb)
  if (!current(wb) || !links.length) return
  const known = links.filter((l) => l.path !== null)
  want(wb, known.map((l) => linkSource(l.path!)))
  if (wb.props.updateLinks === 'never') return
  const ready = known.filter((l) => may(wb, linkSource(l.path!))).map((l) => l.index)
  if (!ready.length) return
  if (wb.props.updateLinks === 'always') await updateLinks(wb, ready)
  else useLinks.setState({ ask: ready })
}

/** Read what a formula just typed (or pasted) refers to and nobody has read yet. */
async function readNew(wb: Workbook, join: boolean): Promise<void> {
  await accessReady(wb)
  await typing
  const fresh = (await usedLinks(wb)).filter((l) => l.unread)
  if (!fresh.length || !current(wb)) return
  const ready = fresh.filter((l) => l.path && may(wb, linkSource(l.path)))
  want(wb, fresh.flatMap((l) => (l.path ? [linkSource(l.path)] : [])))
  const lost = fresh.filter((l) => !l.path || ready.includes(l))
  if (!lost.length) return
  const r = ready.length ? await updateLinks(wb, ready.map((l) => l.index), join) : { failed: [] }
  const typed = lost.filter((l) => typedLinks.delete(statusKey(wb.links[l.index]?.path ?? '')) && (!l.path || r.failed.some((f) => f.index === l.index && f.failure === 'missing')))
  for (const l of typed) if (current(wb) && await askWhere(wb, l.index) === false) break
}

/** Links the user typed whose file has not been looked for yet: the only ones a dialog may come up for. */
const typedLinks = new Set<string>()

/** Like Excel, which opens "Update Values: Book.xlsx" when a typed workbook is not found. */
async function askWhere(wb: Workbook, index: number): Promise<boolean> {
  const name = splitPath(wb.links[index].path).file
  const b = await useUi.getState().showMessage('Mythra Ledger', `“${name}” was not found. Do you want to choose the workbook the formula refers to?`, ['Choose Workbook…', 'Cancel'])
  return b === 'Choose Workbook…' ? changeSource(wb, index) : false
}

/** Choose another file for a link. False when cancelled. */
export async function changeSource(wb: Workbook, index: number): Promise<boolean> {
  const l = wb.links[index], start = l && linkPath(wb, l)
  const path = await dataApi()?.pick('workbook', start && !isWebPath(start) && may(wb, linkSource(start)) ? start : undefined)
  if (!path || !current(wb)) return false
  await allow(wb, [fileSource(path)])
  useLinks.setState({ busy: true })
  const book = await readBook(path).finally(() => useLinks.setState({ busy: false }))
  if (!book || !current(wb)) return false
  const use = (await call(wb, 'linkUses', core.linkUses, [], true) as LinkUse[])[index] ?? { areas: [], names: [] }
  const link = collectLink(book, use, path), gone = link.sheets.filter((s) => s.missing).map((s) => s.name)
  if (gone.length) {
    const b = await useUi.getState().showMessage('Change Source', `“${splitPath(path).file}” has no sheet named ${gone.map((s) => `“${s}”`).join(', ')}. Formulas that use it will show #REF!.`, ['Change Source', 'Cancel'])
    if (b !== 'Change Source' || !current(wb)) return false
  }
  await call(wb, 'changeLinkSource', core.changeLinkSource, [index, path, link])
  report(path, gone.length ? `Error: Sheet not found: ${gone.join(', ')}` : 'OK')
  return true
}

/**
 * Text the user typed: workbooks in it that the document did not refer to before may be read, and
 * so may the web addresses of WEBSERVICE and IMAGE (`before` is what the cell held). A link that was
 * there already needs Enable Content, whoever wrote it.
 */
export function noteTyped(wb: Workbook, text: string, before = ''): void {
  if (!text.startsWith('=')) return
  const known = wb.links.map((l) => statusKey(resolvePath(l.path, wb.folder)))
  const { links } = core.readTypedLinks(wb, text)
  const sources: string[] = []
  for (const l of links) {
    const path = resolvePath(l.path, wb.folder)
    if (known.includes(statusKey(path)) || before.toLowerCase().includes(splitPath(path).file.toLowerCase())) continue
    typedLinks.add(statusKey(l.path))
    if (isAbsolutePath(path)) sources.push(linkSource(path))
  }
  for (const [url] of text.matchAll(/https?:\/\/[^\s"<>]+/gi)) {
    // The user may mean a server on their own network: what they type themselves goes there too.
    const s = !before.includes(url) && webSource(url)
    if (s) sources.push(s.replace(/^web:/, 'local:'))
  }
  if (sources.length) typing = allow(wb, sources).catch((e) => console.error('Could not allow what was typed:', e))
}
/** What was typed last is known to the main process. */
let typing: Promise<void> = Promise.resolve()
export const typedAllowed = (): Promise<void> => typing

/** Open the file of a link in a window of its own. */
export async function openSource(wb: Workbook, index: number): Promise<void> {
  const path = linkPath(wb, wb.links[index])
  if (!path || isWebPath(path)) throw new Error('This workbook cannot be opened from here.')
  await allow(wb, [linkSource(path)])
  const r = await dataApi()?.open(path)
  if (r && 'failure' in r) throw new Error(r.message)
}

let shown: Workbook | null = null, shownPath: string | null = null
const trouble = (e: unknown): void => console.error('Could not resolve the links of this workbook:', e)

/** `wb` was opened from `from` (the template, for a workbook made from one) and is complete. */
export function documentOpened(wb: Workbook, from: string | null): void {
  shown = wb
  shownPath = useDoc.getState().filePath
  useLinks.setState({ status: {}, ask: [] })
  typedLinks.clear()
  void (async () => {
    const ready = openAccess(wb, shownPath)
    await placeWorkbook(wb, from)
    await ready
    await linksOnOpen(wb)
    if (current(wb)) await openQueries(wb)
    if (current(wb)) await onlineOnOpen(wb)
  })().catch(trouble)
}

asksFor((wb) => wb.links.flatMap((l) => { const p = isBookLink(l) ? linkPath(wb, l) : null; return p ? [linkSource(p)] : [] }))

/** Install once: follows the document shown, its changes and its files. */
export function installLinks(): () => void {
  const follow = () => {
    const s = useDoc.getState()
    if (isDocumentLoading() || (s.workbook === shown && s.filePath === shownPath)) return
    if (s.workbook === shown) {
      shownPath = s.filePath
      if (shownPath) rememberAccess(s.workbook, shownPath)
      void placeWorkbook(s.workbook, shownPath).catch(trouble)
      return
    }
    // (whoever opened it may say so themselves in the same step)
    void openAccess(s.workbook, s.filePath)
    setTimeout(() => { if (current(s.workbook) && shown !== s.workbook) documentOpened(s.workbook, s.filePath) }, 0)
  }
  const offDoc = useDoc.subscribe((s, prev) => { if (s.workbook !== prev.workbook || s.filePath !== prev.filePath) follow() })
  let timer: ReturnType<typeof setTimeout> | undefined
  const offChange = onDocChange((cs, wb) => {
    if (!cs.links) return
    clearTimeout(timer)
    const own = cs.origin === 'user'
    timer = setTimeout(() => {
      if (!current(wb)) return
      reviewWanted(wb)
      if (!useLinks.getState().busy) void readNew(wb, own).catch((e) => console.error('Could not read the linked workbook:', e))
    }, 0)
  })
  // Enable Content: what could not be read before is read now.
  const offAllowed = onAllowed((sources) => {
    const wb = useDoc.getState().workbook
    if (!wb.links.length) return
    void (async () => {
      const mine = (await usedLinks(wb)).filter((l) => l.path && sources.includes(linkSource(l.path)) && !typedLinks.has(statusKey(wb.links[l.index].path)))
      if (mine.length) await updateLinks(wb, mine.map((l) => l.index))
    })().catch((e) => console.error('Could not update the links:', e))
  })
  // A linked workbook was saved in another window of this app.
  const offSaved = dataApi()?.onSaved((file) => {
    const wb = useDoc.getState().workbook
    const hit = wb.links.flatMap((l, i) => { const p = isBookLink(l) && linkPath(wb, l); return p && samePath(p, file) && may(wb, linkSource(p)) ? [i] : [] })
    if (hit.length) void updateLinks(wb, hit).catch((e) => console.error('Could not update the links:', e))
  })
  follow()
  return () => { offDoc(); offChange(); offAllowed(); offSaved?.(); clearTimeout(timer) }
}
