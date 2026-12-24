import { ipcRenderer } from 'electron'
import type { Arrangement, OpenWindow, PassedCommand, PointedCell, Pointing, SavedWindow, WindowAnswer, WindowEntry, WindowQuestion, WindowsInfo } from '../shared/views'

const listen = <T>(channel: string, cb: (value: T) => void): (() => void) => {
  const handler = (_event: Electron.IpcRendererEvent, value: T) => cb(value)
  ipcRenderer.on(channel, handler)
  return () => ipcRenderer.removeListener(channel, handler)
}
// MessagePorts reach the page as messages of its own window (see ./files.ts).
const page = globalThis as unknown as { postMessage(message: unknown, targetOrigin: string, transfer?: unknown[]): void }
ipcRenderer.on('views:serve', (event, id: unknown) => page.postMessage({ cellarServeView: id }, '*', event.ports))
ipcRenderer.on('views:connect', (event, state: unknown) => page.postMessage({ cellarConnectView: { state } }, '*', event.ports))

/** Several windows on one workbook (main/windows/views.ts). */
export const viewsApi = {
  /** View > New Window: another window on this workbook, which starts as `state` says. */
  open: (state: unknown): Promise<void> => ipcRenderer.invoke('views:open', state),
  /** The windows a file was saved with, the first one being this. */
  restore: (windows: SavedWindow[]): Promise<void> => ipcRenderer.invoke('views:restore', windows),
  /** The windows on this workbook as they are now, for the file. */
  states: (): Promise<OpenWindow[]> => ipcRenderer.invoke('views:states'),
  /** View > Hide; false: no other window can be seen. */
  hide: (): Promise<boolean> => ipcRenderer.invoke('views:hide'),
  /** An attached window listens for its document. */
  ready: (): void => ipcRenderer.send('views:ready'),
  /** ... and has it: it can be shown. */
  shown: (): void => ipcRenderer.send('views:shown'),
  /** The document of this window was replaced or lost: its other windows go. */
  closeOthers: (): void => ipcRenderer.send('views:close-others'),
  /** Finish what is being typed in them; false: one of them needs an answer first, and is in front now. */
  finishOthers: (): Promise<boolean> => ipcRenderer.invoke('views:finish-others'),
  onClosed: (cb: (id: number) => void) => listen('views:closed', cb),
  onInfo: (cb: (info: WindowsInfo) => void) => listen('views:info', cb),
  onQuestion: (cb: (q: WindowQuestion) => void) => listen('views:question', cb),
  answer: (id: string, a: WindowAnswer): void => ipcRenderer.send('views:answer', id, a),
  /** Run a command in the first window; `front`: it comes to the front for it. */
  pass: (command: PassedCommand, front: boolean): void => ipcRenderer.send('views:pass', command, front),
  onPassed: (cb: (command: PassedCommand) => void) => listen('views:passed', cb),
  /** Something in this window needs an answer. */
  front: (): void => ipcRenderer.send('views:front'),
  /** What was copied (null: no longer), for the other windows on the workbook. */
  clip: (clip: unknown): void => ipcRenderer.send('views:clip', clip),
  onClip: (cb: (clip: unknown) => void) => listen('views:clip', cb),
  /** A formula written here can take cells of the other windows (null: no longer) ... */
  pointing: (p: Pointing | null): void => ipcRenderer.send('views:pointing', p),
  onPointing: (cb: (p: Pointing | null) => void) => listen('views:pointing', cb),
  /** ... and one was pressed there. */
  point: (cell: PointedCell): void => ipcRenderer.send('views:point', cell),
  onPoint: (cb: (cell: PointedCell) => void) => listen('views:point', cb),
  list: (): Promise<WindowEntry[]> => ipcRenderer.invoke('views:list'),
  activate: (id: number): void => ipcRenderer.send('views:activate', id),
  next: (back: boolean): void => ipcRenderer.send('views:next', back),
  arrange: (how: Arrangement, sameWorkbook: boolean): Promise<void> => ipcRenderer.invoke('views:arrange', how, sameWorkbook),
  /** Side by side with that window; null: no longer. */
  compare: (id: number | null): Promise<void> => ipcRenderer.invoke('views:compare', id),
  sync: (on: boolean): void => ipcRenderer.send('views:sync', on),
  resetPosition: (): void => ipcRenderer.send('views:reset-position'),
  /** Scrolled by so many rows and columns. */
  /** `pane`: the one scrolled, see grid/panes.ts. */
  scrolled: (rows: number, cols: number, pane: string): void => ipcRenderer.send('views:scrolled', rows, cols, pane),
  onScroll: (cb: (by: { rows: number; cols: number; pane: string }) => void) => listen('views:scroll', cb)
}
