import { ipcRenderer, webUtils } from 'electron'

// MessagePorts cannot cross contextBridge as arguments: hand them to this page via postMessage on
// its own window (the receiver checks event.source === window).
const page = globalThis as unknown as { postMessage(message: unknown, targetOrigin: string, transfer?: unknown[]): void }
ipcRenderer.on('io:port', event => page.postMessage({ cellarIoPort: true }, '*', event.ports))
ipcRenderer.on('io:host-exit', () => page.postMessage({ cellarIoHostExit: true }, '*'))
ipcRenderer.on('io:save-notice', (_event, text: unknown) => { if (typeof text === 'string') page.postMessage({ cellarIoSaveNotice: text }, '*') })

export const filesApi = {
  openDialog: (): Promise<string | null> => ipcRenderer.invoke('files:open-dialog'),
  read: (path: string): Promise<Uint8Array> => ipcRenderer.invoke('files:read', path),
  /** `lock` (here and below): the document's password lock (./security.ts); the file is encrypted with it. */
  save: (bytes: Uint8Array, path?: string, lock?: string): Promise<string | null> => ipcRenderer.invoke('files:save', bytes, path, lock),
  /** Save uncompressed OOXML parts; main zips them with native parallel deflate. */
  savePackage: (parts: { name: string; data: Uint8Array | Uint8Array[]; store?: boolean }[], path?: string, lock?: string): Promise<string | null> => ipcRenderer.invoke('files:save-package', parts, path, lock),
  /** Background save through the io-host (see src/core/io/save). */
  saveHost: (request: unknown, path?: string, lock?: string): Promise<{ path: string | null; result?: { bytes: number; ms: number; blocks: number; reusedBlocks: number }; error?: { code: 'crashed' | 'missing' | 'failed'; message: string } } | null> => ipcRenderer.invoke('files:save-host', request, path, lock),
  dropSaveCache: (docId: string): Promise<void> => ipcRenderer.invoke('files:drop-save-cache', docId),
  /** Ask main for a direct io-host MessagePort (delivered to the page as a 'cellar-io-port' message). */
  ioPort: (): Promise<boolean> => ipcRenderer.invoke('files:io-port'),
  /** Main validates/approves the destination of one direct-port save; null when cancelled. */
  approveHostSave: (path?: string, lock?: string): Promise<{ token: string; path: string } | null> => ipcRenderer.invoke('files:approve-host-save', path, lock),
  saveAsDialog: (suggestedPath?: string): Promise<string | null> => ipcRenderer.invoke('files:save-as-dialog', suggestedPath),
  exportCsv: (text: string, suggestedPath?: string): Promise<string | null> => ipcRenderer.invoke('files:export-csv', text, suggestedPath),
  exportOds: (bytes: Uint8Array, suggestedPath?: string): Promise<string | null> => ipcRenderer.invoke('files:export-ods', bytes, suggestedPath),
  recent: (): Promise<string[]> => ipcRenderer.invoke('files:recent'),
  /** Insert › Pictures: native open dialog; validated image bytes, or null when cancelled. */
  pickImage: (): Promise<{ name: string; mime: string; data: Uint8Array } | null> => ipcRenderer.invoke('files:pick-image'),
  /** Electron no longer exposes File.path. webUtils is the supported drag/drop bridge. */
  pathForFile: (file: File): string => webUtils.getPathForFile(file)
}
