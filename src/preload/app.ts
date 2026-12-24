import { ipcRenderer } from 'electron'
import type { AppCommand } from '../shared/appCommands'

export interface DirtyQuery { id: string; action: 'query' | 'save' }
export interface DirtyResponse { dirty: boolean; saved?: boolean; revision?: number }
export interface DocumentState { path: string | null; dirty: boolean; title?: string; revision?: number; readOnly?: boolean }

function listen<T>(channel: string, cb: (value: T) => void): () => void {
  const handler = (_event: Electron.IpcRendererEvent, value: T) => cb(value)
  ipcRenderer.on(channel, handler)
  return () => ipcRenderer.removeListener(channel, handler)
}
export const appApi = {
  onQuitPending: (cb: (pending: boolean) => void): (() => void) => listen('app:quit-pending', cb),
  getQuitPending: (): Promise<boolean> => ipcRenderer.invoke('app:quit-pending'),
  onCommand: (cb: (command: AppCommand) => void): (() => void) => listen('app:command', cb),
  setTitle: (state: DocumentState): void => ipcRenderer.send('app:document-state', state),
  onDirtyQuery: (cb: (query: DirtyQuery) => void): (() => void) => listen('app:dirty-query', cb),
  respondDirtyQuery: (id: string, response: DirtyResponse): void => ipcRenderer.send('app:dirty-response', id, response),
  onOpenFile: (cb: (path: string) => void): (() => void) => {
    const off = listen('app:open-file', cb)
    ipcRenderer.send('app:files-ready')
    return off
  },
  confirmReplace: (): Promise<boolean> => ipcRenderer.invoke('app:confirm-replace'),
  newWindow: (): Promise<void> => ipcRenderer.invoke('app:new-window'),
  close: (): void => ipcRenderer.send('app:close'),
  print: (): Promise<void> => ipcRenderer.invoke('app:print'),
  showError: (message: string): Promise<void> => ipcRenderer.invoke('app:show-error', message),
  version: (): Promise<string> => ipcRenderer.invoke('app:version'),
  /** Checks GitHub for a newer release; the main process shows the result in native dialogs. */
  checkForUpdates: (): Promise<void> => ipcRenderer.invoke('app:check-updates')
}
