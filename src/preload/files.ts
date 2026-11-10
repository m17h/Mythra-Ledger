import { ipcRenderer, webUtils } from 'electron'

export const filesApi = {
  openDialog: (): Promise<string | null> => ipcRenderer.invoke('files:open-dialog'),
  read: (path: string): Promise<Uint8Array> => ipcRenderer.invoke('files:read', path),
  save: (bytes: Uint8Array, path?: string): Promise<string | null> => ipcRenderer.invoke('files:save', bytes, path),
  saveAsDialog: (suggestedPath?: string): Promise<string | null> => ipcRenderer.invoke('files:save-as-dialog', suggestedPath),
  exportCsv: (text: string, suggestedPath?: string): Promise<string | null> => ipcRenderer.invoke('files:export-csv', text, suggestedPath),
  recent: (): Promise<string[]> => ipcRenderer.invoke('files:recent'),
  /** Electron no longer exposes File.path. webUtils is the supported drag/drop bridge. */
  pathForFile: (file: File): string => webUtils.getPathForFile(file)
}
