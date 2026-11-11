/**
 * Preload: exposes a typed `window.api` to the renderer. Each feature owns a
 * sub-namespace defined in its own file (./files.ts, ./claude.ts).
 */
import { contextBridge } from 'electron'
import { claudeApi } from './claude'
import { filesApi } from './files'
import { appApi } from './app'
import { printApi, recoveryApi, spellApi, themeApi } from './features'

const api = {
  platform: process.platform,
  files: filesApi,
  app: appApi,
  claude: claudeApi,
  print: printApi,
  recovery: recoveryApi,
  spell: spellApi,
  theme: themeApi
}

export type AppApi = typeof api

contextBridge.exposeInMainWorld('api', api)
