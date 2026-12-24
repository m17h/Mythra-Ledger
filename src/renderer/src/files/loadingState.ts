/**
 * Read-only state while a workbook streams in (progressive open). Dependency-free so the command
 * registry, the cell editor and the clipboard can consult it without importing the importer.
 */

export interface OpenState {
  /** Fraction 0..1 while a progressive open is running, else null. */
  progress: number | null
  name: string | null
}

let state: OpenState = { progress: null, name: null }
const listeners = new Set<(s: OpenState) => void>()
let statusSink: ((text: string | null) => void) | null = null
let hintUntil = 0

export function getOpenState(): OpenState { return state }
export function onOpenState(cb: (s: OpenState) => void): () => void { listeners.add(cb); return () => listeners.delete(cb) }
export function setOpenState(next: OpenState): void {
  state = next
  for (const l of listeners) l(state)
}
/** True while a workbook is still streaming in (the document is read-only). */
export function isDocumentLoading(): boolean { return state.progress !== null }

/** Where status-bar text goes (set by the open flow). */
export function setLoadingStatusSink(sink: ((text: string | null) => void) | null): void { statusSink = sink }
/** Progress text, unless a read-only hint is showing. */
export function loadingStatus(text: string | null): void {
  if (text !== null && Date.now() < hintUntil) return
  statusSink?.(text)
}

export const READ_ONLY_HINT = 'Still opening — editing is available as soon as the workbook has loaded (Esc cancels opening)'

/** What is running over several steps that nobody may get in between (a saved action), in words. */
let busy: string | null = null
export const setBusy = (what: string | null): void => { busy = what }
export const busyWith = (): string | null => busy
/** Whether the document takes no edits now: it is still loading, or something runs on it. */
export const isReadOnlyNow = (): boolean => isDocumentLoading() || busy !== null

/** Tell the user why an edit did nothing. Returns true when the document takes none. */
export function blockIfLoading(): boolean {
  if (!isReadOnlyNow()) return false
  hintUntil = Date.now() + 2500
  statusSink?.(isDocumentLoading() ? READ_ONLY_HINT : `${busy} is running`)
  return true
}

/**
 * Commands that never change the document (selection, scrolling, copy, view, app/file chrome).
 * Everything else is disabled while loading. View properties (zoom, gridlines, headers) are
 * written with origin 'system', which the loading guard lets through.
 */
const SAFE = new Set([
  'edit.copy', 'edit.selectAll', 'edit.find', 'edit.goTo', 'edit.cancel', 'edit.openLink',
  'sheet.next', 'sheet.prev', 'claude.focus', 'claude.newChat', 'app.options', 'app.settings'
])
const UNSAFE_VIEW = new Set(['view.freezePanes', 'view.freezeTopRow', 'view.freezeFirstCol', 'view.unfreezePanes'])

export function commandAllowedWhileLoading(id: string): boolean {
  if (SAFE.has(id) || id.startsWith('file.') || id.startsWith('nav.') || id.startsWith('select.')) return true
  return id.startsWith('view.') && !UNSAFE_VIEW.has(id)
}
