/**
 * This window among the windows of its workbook (View > New Window, main/windows/views.ts). The
 * first window has the document and serves the others; an attached one passes on what belongs to the
 * document as a whole: files, Claude, data from outside. See docs/ARCHITECTURE.md, "Several windows".
 */
import type { PassedCommand, WindowAnswer, WindowQuestion } from '../../../shared/views'
import type { Workbook } from '@core/model/workbook'
import { getCommand, run, setPassing } from '../commands/registry'
import { noteTyped } from '../data/links'
import { commitEdit } from '../editing/session'
import { focusGrid } from '../grid/controller'
import { clipsOf, keepClip } from '../host/clips'
import { hostClient, hostFor } from '../host/current'
import { HostCore } from '../host/hostCore'
import { isClipRef } from '../host/modules'
import { serveView } from '../host/views'
import { withQuitWork } from '../lifecycle/quitGate'
import { useDoc, type Selection } from '../state/doc'
import { useUi, type BackstagePage, type ClipState } from '../state/ui'
import { connection, isAttached } from './attached'
import { viewsApi } from './api'
import { windowNow } from './fileWindows'
import { useViews } from './state'
import { installPointing } from './pointing'
import { followScroll } from './syncScroll'
import { applyView, captureView, isWindowView } from './viewState'

export { viewsApi }

// ----- the window with the document ------------------------------------------------------------------

/** Attached windows served in this page (the DocumentHost serves them in its worker). */
const served = new Map<number, () => void>()
/** Give the window at the other end of the port the document of this one. */
export function serve(id: number, port: MessagePort, wb: Workbook = useDoc.getState().workbook): void {
  const host = hostFor(wb)
  if (host) return void host.openView(id, port).catch((e) => { console.error('Could not open another window on the workbook:', e); port.close() })
  served.get(id)?.()
  served.set(id, serveView(port, (out) => new HostCore(out, { inProcess: false, view: wb })))
}
function closed(id: number): void {
  served.get(id)?.()
  served.delete(id)
  if (hostClient() && !isAttached()) void hostClient()!.closeView(id).catch(() => {})
}
/** Another document came: the other windows were on the one before. */
export function endViews(): void {
  for (const end of served.values()) end()
  served.clear()
  if (useViews.getState().count > 1) viewsApi()?.closeOthers()
}

function passed(p: PassedCommand): void {
  if (!useUi.getState().editing || p.command.startsWith('@')) return obey(p)
  // Something is half typed here: it is finished first, or the command waits for another time.
  void settle().then((ok) => (ok ? obey(p) : viewsApi()?.front())).catch((e) => console.error('A command of another window could not be run:', e))
}
function obey({ command, arg, context }: PassedCommand): void {
  const doc = useDoc.getState()
  if (context && doc.workbook.getSheet(context.sheetId)) {
    doc.setActiveSheet(context.sheetId)
    useDoc.setState({ selection: context.selection as Selection })
  }
  if (command === '@typed') { const t = arg as { text: string; before: string }; return noteTyped(doc.workbook, String(t.text), String(t.before)) }
  if (command === '@open') return void window.dispatchEvent(new CustomEvent('cellar:open-path', { detail: arg }))
  if (command === '@backstage') return useUi.getState().set({ backstage: arg as BackstagePage, menu: null })
  // A question about it (a password, what a file would lose) is asked here: come to the front then.
  const off = useUi.subscribe((s, was) => { if (s.dialog && !was.dialog) { off(); viewsApi()?.front() } })
  setTimeout(off, 15_000)
  if (command.startsWith('file.')) window.dispatchEvent(new CustomEvent('cellar:command', { detail: command }))
  else run(command, arg)
}

// ----- an attached window ----------------------------------------------------------------------------

/** Commands the first window runs: `front` when it has something to show; `here`: with the sheet and selection of this one. */
function passing(id: string): { front: boolean; here: boolean } | null {
  if (id.startsWith('claude.') || id === 'view.toggleClaude') return { front: true, here: true }
  if (id === 'data.refresh' || id === 'data.refreshAll' || id === 'data.cancelRefresh') return { front: false, here: id === 'data.refresh' }
  if (/^data\.(from[A-Z]|editLinks$|appendQueries$|mergeQueries$|queries$|queryProperties$|forgetTrust$)/.test(id)) return { front: true, here: true }
  if (id === 'file.save') return { front: !useDoc.getState().filePath || !!useViews.getState().doc?.readOnly, here: false }
  if (['file.saveAs', 'file.open', 'file.encrypt'].includes(id)) return { front: true, here: false }
  return id === 'file.exportCsv' || id === 'file.exportOds' ? { front: true, here: true } : null
}
const here = (): PassedCommand['context'] => { const s = useDoc.getState(); return { sheetId: s.activeSheetId, selection: s.selection } }
export function pass(command: string, arg: unknown, how: { front: boolean; here: boolean }): void {
  viewsApi()?.pass({ command, ...(arg === undefined ? {} : { arg: structuredClone(arg) }), ...(how.here ? { context: here() } : {}) }, how.front)
}
/** File commands of an attached window that the first one runs. True when `id` was one. */
export function passFile(id: string): boolean {
  const how = passing(id)
  if (!how) return false
  // What was typed reaches the document before the command does.
  void settle().then((ok) => { if (ok) pass(id, undefined, how) }).catch((e) => console.error('The command could not be passed on:', e))
  return true
}
export const passBackstage = (page: BackstagePage): void => pass('@backstage', page, { front: true, here: false })

// ----- both ------------------------------------------------------------------------------------------

async function settle(): Promise<boolean> {
  if (useUi.getState().editing && await commitEdit(null) === false) return false
  // What was committed has reached the document.
  return hostClient() ? hostClient()!.barrier() : true
}
async function answer(q: WindowQuestion): Promise<WindowAnswer> {
  if (q.what === 'take') { if (isWindowView(q.state)) applyView(q.state); return { ok: true } }
  if (q.what === 'place') return { ok: true, state: windowNow() }
  if (!await withQuitWork(settle)) return { ok: false }
  return q.what === 'state' ? { ok: true, state: captureView() } : { ok: true }
}

/** The copied cells, for the other windows of the workbook: they paste formulas and formats too. */
function shareClip(clip: ClipState | null): void {
  const wb = useDoc.getState().workbook
  if (clip && clip.text.length > 4_000_000) return
  viewsApi()?.clip(clip && { ...clip, data: isClipRef(clip.data) ? clip.data : keepClip(wb, clip.data) })
}
function takeClip(clip: ClipState | null): void {
  const wb = useDoc.getState().workbook
  if (clip && !hostFor(wb)) {
    const data = isClipRef(clip.data) ? clipsOf(wb).map.get(clip.data.__hostClip) : null
    if (!data) return
    clip = { ...clip, data: data as ClipState['data'] }
  }
  lastClip = clip
  useUi.getState().set({ clip })
}
let lastClip: ClipState | null = null

/** What View > New Window does: `commitEdit` first, so that the new window shows what was typed. */
export async function newWindow(): Promise<void> {
  if (useUi.getState().editing && await commitEdit(null) === false) return
  await viewsApi()?.open(captureView())
}

/** View > Hide: what is being typed is finished first. */
export async function hideWindow(): Promise<void> {
  if (useUi.getState().editing && await commitEdit(null) === false) return
  if (await viewsApi()?.hide() === false) void useUi.getState().showMessage('Hide', 'This is the only window that can be seen. Open another one first.')
}

/** Install once per page, after the commands are registered. */
export function installWindows(): () => void {
  const api = viewsApi()
  if (!api) return () => {}
  const attached = isAttached()
  const offs = [
    api.onInfo((info) => {
      useViews.setState({ ...info, doc: info.doc })
      if (attached && info.doc) useDoc.getState().follow({ filePath: info.doc.path, dirty: info.doc.dirty })
    }),
    api.onQuestion((q) => { void answer(q).catch((e): WindowAnswer => { console.error('Could not answer about this window:', e); return { ok: false } }).then((a) => api.answer(q.id, a)) }),
    api.onScroll(followScroll),
    installPointing(api),
    api.onClip((clip) => takeClip(clip as ClipState | null)),
    useUi.subscribe((s) => {
      if (s.clip === lastClip) return
      lastClip = s.clip
      if (useViews.getState().count > 1) shareClip(s.clip)
    })
  ]
  if (attached) {
    setPassing((id) => { const how = passing(id); return how && { enabled: () => !/^data\.(refresh$|queryProperties$|editLinks$|appendQueries$|mergeQueries$)/.test(id) || getCommand(id)?.enabled?.() !== false, run: (arg) => pass(id, arg, how) } })
    // The document is here: show it as the window it was opened from did.
    void hostClient()?.ready.then(() => {
      if (isWindowView(connection.state)) applyView(connection.state)
      api.shown()
      focusGrid()
    })
  } else {
    const message = (e: MessageEvent) => {
      const id = e.source === window && (e.data as { cellarServeView?: unknown } | null)?.cellarServeView
      if (typeof id === 'number' && e.ports[0]) serve(id, e.ports[0])
    }
    window.addEventListener('message', message)
    offs.push(() => window.removeEventListener('message', message), api.onPassed(passed), api.onClosed(closed),
      useDoc.subscribe((s, was) => { if (s.workbook !== was.workbook) endViews() }))
  }
  return () => { for (const off of offs) off(); setPassing(null) }
}

/** Text typed in an attached window: which files and addresses it may read is known to the first one. */
export function passTyped(text: string, before: string): void { pass('@typed', { text, before }, { front: false, here: false }) }
export const canUseWindows = (): boolean => !!viewsApi() && !useUi.getState().editing
