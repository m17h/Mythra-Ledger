import { app, BrowserWindow, protocol } from 'electron'
import { join, resolve } from 'node:path'
import { registerClaudeIpc } from './claude'
import { attachSession, loadRecentFiles, openInWindow, registerFileIpc, supportedFile } from './io/session'
import { installMenu } from './menu'
import { registerQuitHandler } from './quit'
import { registerUpdateIpc, startUpdateChecks } from './updater'
import { isQuitPending } from './quitState'
import { beside, initialBounds, rememberBounds } from './windows/bounds'
import { registerViewsIpc, trackWindow } from './windows/views'
import { loadTheme, registerThemeIpc, windowBackground } from './theme'
import { registerRecoveryIpc, trackRecoveryWindow } from './recovery'
import { registerPrintIpc } from './print'
import { registerPasswordIpc } from './passwords'
import { registerRegionIpc } from './region'
import { registerDataIpc } from './data'
import { registerVersionIpc } from './versions'
import { attachSpellMenu, registerSpellIpc } from './spell'
import { createRendererHandler } from './rendererProtocol'
import { isMigratingStorage, migrateLegacyStorage, registerStorageMigrationIpc } from './storageMigration'
import { RENDERER_URL } from '../shared/rendererPolicy'
import { migrateLegacyUserData } from './legacyData'
import appIcon from '../../build/window-icon.png?asset'

// Must precede app.ready. Do not bypass CSP or web security.
protocol.registerSchemesAsPrivileged([{ scheme: 'app', privileges: {
  standard: true, secure: true, supportFetchAPI: true, corsEnabled: true
} }])

const earlyFiles: string[] = []
let windowsReady = false
function argvFiles(argv: string[], cwd = process.cwd()): string[] {
  return argv.slice(app.isPackaged ? 1 : 2).filter(a => !a.startsWith('-') && supportedFile(a)).map(a => resolve(cwd, a))
}
/** `of`: another window on the document of that one (windows/views.ts). */
function createWindow(of?: { from: BrowserWindow; state: unknown }): BrowserWindow {
  const win = new BrowserWindow({
    ...(of ? beside(of.from) : initialBounds()), minWidth: 900, minHeight: 600, title: 'Untitled — Mythra Ledger', show: false,
    backgroundColor: windowBackground(),
    // Window/taskbar icon in development (packaged builds use the executable's icon; macOS uses the bundle).
    ...(process.platform === 'darwin' ? {} : { icon: appIcon }),
    webPreferences: { preload: join(import.meta.dirname, '../preload/index.mjs'), sandbox: false, contextIsolation: true, nodeIntegration: false, spellcheck: true }
  })
  attachSession(win); trackWindow(win, of && { group: of.from, state: of.state }); attachSpellMenu(win)
  // An attached window has nothing to recover, and is shown when it has its document (or cannot get it).
  if (of) setTimeout(() => { if (!win.isDestroyed() && !win.isVisible()) win.show() }, 5000)
  else { rememberBounds(win); trackRecoveryWindow(win); win.on('ready-to-show', () => win.show()) }
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  win.webContents.on('will-navigate', (event, url) => { if (url !== win.webContents.getURL()) event.preventDefault() })
  const base = (!app.isPackaged && process.env.ELECTRON_RENDERER_URL) || RENDERER_URL
  // Experimental DocumentHost (docs/PERFORMANCE_PLAN.md): CELLAR_DOCHOST=1 runs documents in a worker.
  const query = [...(process.env.CELLAR_DOCHOST === '1' ? ['dochost=1'] : []), ...(of ? ['attach=1'] : [])].join('&')
  void win.loadURL(query ? base + (base.includes('?') ? '&' : '?') + query : base)
  return win
}
const newWindow = (): BrowserWindow => createWindow()
function openFiles(paths: string[]): void {
  if (isQuitPending()) return
  for (const path of paths) {
    if (!windowsReady) earlyFiles.push(path)
    // Each OS-opened document needs its own window, not a chain of replacements.
    else openInWindow(createWindow(), path)
  }
}
app.setName('Mythra Ledger')
// Renamed from "Cellar": bring the old profile's settings, recent files and Claude history along once.
migrateLegacyUserData(app.getPath('userData'), 'Mythra Ledger')
if (!app.requestSingleInstanceLock()) app.quit()
else {
  app.on('second-instance', (_event, argv, cwd) => {
    const paths = argvFiles(argv, cwd)
    if (paths.length) openFiles(paths)
    else { const win = BrowserWindow.getAllWindows()[0]; if (win) { if (win.isMinimized()) win.restore(); win.show(); win.focus() } }
  })
  app.on('open-file', (event, path) => { event.preventDefault(); if (supportedFile(path)) openFiles([path]) })
  registerQuitHandler()
  void app.whenReady().then(async () => {
    protocol.handle('app', createRendererHandler(join(import.meta.dirname, '../renderer')))
    registerStorageMigrationIpc()
    registerRegionIpc()
    await migrateLegacyStorage()
    registerClaudeIpc()
    registerFileIpc(newWindow)
    registerViewsIpc((from, state) => createWindow({ from, state }))
    loadTheme(); registerThemeIpc(); registerRecoveryIpc(newWindow); registerPrintIpc(); registerPasswordIpc(); registerDataIpc((path) => openInWindow(createWindow(), path)); registerSpellIpc(); registerUpdateIpc(); registerVersionIpc(newWindow)
    await loadRecentFiles(() => installMenu(newWindow))
    installMenu(newWindow)
    const win = createWindow()
    windowsReady = true
    startUpdateChecks()
    const paths = [...new Set([...argvFiles(process.argv), ...earlyFiles.splice(0)])]
    paths.forEach((path, index) => openInWindow(index === 0 ? win : createWindow(), path))
    app.on('activate', () => { if (!isQuitPending() && !BrowserWindow.getAllWindows().length) createWindow() })
  })
  app.on('window-all-closed', () => { if (isMigratingStorage()) return; if (process.platform !== 'darwin') app.quit() })
}
