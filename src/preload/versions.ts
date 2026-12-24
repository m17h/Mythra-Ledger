import { ipcRenderer } from 'electron'
import type { VersionInfo, VersionLimits, VersionList, VersionSummary, VersionUsage } from '../shared/versions'

/** Version history of saved workbooks (main/versions). Paths are those of the workbook, not of its versions. */
export const versionsApi = {
  list: (path: string): Promise<VersionList> => ipcRenderer.invoke('versions:list', path),
  /** `lock`: that of the document shown. A version it does not open comes back encrypted. */
  read: (path: string, id: string, lock?: string): Promise<{ bytes: Uint8Array; info: VersionInfo }> => ipcRenderer.invoke('versions:read', path, id, lock),
  /** Keep what the window shows, or (null) the file as it is on disk. */
  add: (path: string, bytes: Uint8Array | null, options: { name?: string; kept?: boolean }, lock?: string): Promise<VersionInfo> => ipcRenderer.invoke('versions:add', path, bytes, options, lock),
  update: (path: string, id: string, change: { name?: string; kept?: boolean; summary?: VersionSummary }): Promise<void> => ipcRenderer.invoke('versions:update', path, id, change),
  remove: (path: string, ids: string[]): Promise<void> => ipcRenderer.invoke('versions:remove', path, ids),
  /** Whether versions of this workbook are kept. */
  setOff: (path: string, off: boolean): Promise<void> => ipcRenderer.invoke('versions:off', path, off),
  limits: (): Promise<VersionLimits> => ipcRenderer.invoke('versions:limits'),
  setLimits: (limits: VersionLimits): Promise<VersionLimits> => ipcRenderer.invoke('versions:set-limits', limits),
  usage: (): Promise<VersionUsage> => ipcRenderer.invoke('versions:usage'),
  removeAll: (): Promise<void> => ipcRenderer.invoke('versions:remove-all'),
  /** Read-only in a new window. */
  open: (path: string, id: string): Promise<void> => ipcRenderer.invoke('versions:open', path, id),
  /** The version this window was opened for, once. */
  pending: (): Promise<{ bytes: Uint8Array; info: VersionInfo; title: string } | null> => ipcRenderer.invoke('versions:pending')
}
