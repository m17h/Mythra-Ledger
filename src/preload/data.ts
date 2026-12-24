import { ipcRenderer } from 'electron'
import type { FileReply, FolderEntry, Reply, WebReply } from '../shared/dataSources'

type PickKind = 'workbook' | 'text' | 'json' | 'sqlite' | 'folder'
export interface DatabaseTable { name: string; view: boolean }
export interface DatabaseRows { columns: string[]; rows: unknown[][]; more: boolean }

/** What a document reads outside itself (src/main/data). `id` names a request, for `cancel`. */
export const dataApi = {
  /** The window shows this document now; what the user allowed it to read before. */
  document: (doc: string, path: string | null): Promise<string[]> => ipcRenderer.invoke('data:document', doc, path),
  allow: (doc: string, path: string | null, sources: string[]): Promise<void> => ipcRenderer.invoke('data:allow', doc, path, sources),
  /** Forget which documents were allowed to read what. */
  forget: (): Promise<void> => ipcRenderer.invoke('data:forget'),
  pick: (kind: PickKind, start?: string): Promise<string | null> => ipcRenderer.invoke('data:pick', kind, start),
  file: (id: string, path: string): Promise<Reply<FileReply>> => ipcRenderer.invoke('data:file', id, path),
  folder: (id: string, path: string): Promise<Reply<{ files: FolderEntry[]; more: boolean }>> => ipcRenderer.invoke('data:folder', id, path),
  sqliteTables: (id: string, path: string): Promise<Reply<DatabaseTable[]>> => ipcRenderer.invoke('data:sqlite', id, path),
  sqliteRows: (id: string, path: string, table: string): Promise<Reply<DatabaseRows>> => ipcRenderer.invoke('data:sqlite', id, path, table),
  web: (id: string, url: string, options?: { maxBytes?: number; timeoutMs?: number; accept?: string }): Promise<Reply<WebReply>> => ipcRenderer.invoke('data:web', id, url, options),
  /** Open a linked workbook in a window of its own. */
  open: (path: string): Promise<Reply<null>> => ipcRenderer.invoke('data:open', path),
  cancel: (id: string): void => ipcRenderer.send('data:cancel', id),
  /** A file was saved in another window. */
  onSaved: (cb: (path: string) => void): (() => void) => {
    const listener = (_event: unknown, path: unknown) => { if (typeof path === 'string') cb(path) }
    ipcRenderer.on('data:saved', listener)
    return () => { ipcRenderer.removeListener('data:saved', listener) }
  }
}
