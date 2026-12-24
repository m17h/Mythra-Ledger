/**
 * Preload: exposes a typed `window.api` to the renderer. Each feature owns a
 * sub-namespace defined in its own file (./files.ts, ./claude.ts).
 */
import { contextBridge, ipcRenderer } from 'electron'
import { claudeApi } from './claude'
import { filesApi } from './files'
import { appApi } from './app'
import { printApi, recoveryApi, spellApi, themeApi } from './features'
import { securityApi } from './security'
import { dataApi } from './data'
import { versionsApi } from './versions'
import { copyLegacyStorage } from './storageMigration'

const api = {
  platform: process.platform,
  files: filesApi,
  app: appApi,
  claude: claudeApi,
  data: dataApi,
  print: printApi,
  recovery: recoveryApi,
  security: securityApi,
  spell: spellApi,
  theme: themeApi,
  versions: versionsApi
}

export type AppApi = typeof api

contextBridge.exposeInMainWorld('api', api)

// One-time carry-over of preferences saved under the old file:// origin (see main/storageMigration.ts).
// Runs before the app's scripts; never overwrites a key the current origin already has.
try {
  const copied = copyLegacyStorage(ipcRenderer.sendSync('app:legacy-storage'), localStorage)
  if (copied) ipcRenderer.send('app:legacy-storage-ack', copied)
} catch { /* storage unavailable: preferences just start at defaults */ }
