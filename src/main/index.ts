import { app, BrowserWindow } from 'electron'
import { join, resolve } from 'node:path'
import { registerClaudeIpc } from './claude'
import { attachSession, loadRecentFiles, openInWindow, registerFileIpc, supportedFile } from './io/session'
import { installMenu } from './menu'
import { registerQuitHandler } from './quit'
import { initialBounds, rememberBounds } from './windows/bounds'
import { loadTheme, registerThemeIpc, windowBackground } from './theme'
import { registerRecoveryIpc, trackRecoveryWindow } from './recovery'
import { registerPrintIpc } from './print'
import { attachSpellMenu, registerSpellIpc } from './spell'

const earlyFiles: string[] = []
let windowsReady = false
function argvFiles(argv: string[], cwd = process.cwd()): string[] {
  return argv.slice(app.isPackaged ? 1 : 2).filter(a => !a.startsWith('-') && supportedFile(a)).map(a => resolve(cwd, a))
}
function createWindow(): BrowserWindow {
  const win = new BrowserWindow({
    ...initialBounds(), minWidth: 900, minHeight: 600, title: 'Untitled — Cellar', show: false,
    backgroundColor: windowBackground(),
    webPreferences: { preload: join(import.meta.dirname, '../preload/index.mjs'), sandbox: false, contextIsolation: true, nodeIntegration: false, spellcheck: true }
  })
  attachSession(win); rememberBounds(win); trackRecoveryWindow(win); attachSpellMenu(win)
  win.on('ready-to-show', () => win.show())
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  win.webContents.on('will-navigate', (event, url) => { if (url !== win.webContents.getURL()) event.preventDefault() })
  if (process.env.ELECTRON_RENDERER_URL) void win.loadURL(process.env.ELECTRON_RENDERER_URL)
  else void win.loadFile(join(import.meta.dirname, '../renderer/index.html'))
  return win
}
function openFiles(paths: string[]): void {
  for (const path of paths) {
    if (!windowsReady) earlyFiles.push(path)
    // Each OS-opened document needs its own window, not a chain of replacements.
    else openInWindow(createWindow(), path)
  }
}
app.setName('Cellar')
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
    registerClaudeIpc()
    registerFileIpc(createWindow)
    loadTheme(); registerThemeIpc(); registerRecoveryIpc(createWindow); registerPrintIpc(); registerSpellIpc()
    await loadRecentFiles(() => installMenu(createWindow))
    installMenu(createWindow)
    const win = createWindow()
    windowsReady = true
    const paths = [...new Set([...argvFiles(process.argv), ...earlyFiles.splice(0)])]
    paths.forEach((path, index) => openInWindow(index === 0 ? win : createWindow(), path))
    app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) createWindow() })
  })
  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit() })
}
