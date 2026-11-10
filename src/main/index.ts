import { app, BrowserWindow } from 'electron'
import { join, resolve } from 'node:path'
import { registerClaudeIpc } from './claude'
import { attachSession, bypassAllClose, confirmDiscard, loadRecentFiles, openInWindow, registerFileIpc, supportedFile } from './io/session'
import { installMenu } from './menu'
import { initialBounds, rememberBounds } from './windows/bounds'

const earlyFiles: string[] = []
let quitting = false
let quitApproved = false
function argvFiles(argv: string[], cwd = process.cwd()): string[] {
  return argv.slice(app.isPackaged ? 1 : 2).filter(a => !a.startsWith('-') && supportedFile(a)).map(a => resolve(cwd, a))
}
function createWindow(): BrowserWindow {
  const win = new BrowserWindow({
    ...initialBounds(), minWidth: 900, minHeight: 600, title: 'Untitled — Cellar', show: false,
    backgroundColor: '#f8f7f3',
    webPreferences: { preload: join(import.meta.dirname, '../preload/index.mjs'), sandbox: false, contextIsolation: true, nodeIntegration: false }
  })
  attachSession(win); rememberBounds(win)
  win.on('ready-to-show', () => win.show())
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  win.webContents.on('will-navigate', (event, url) => { if (url !== win.webContents.getURL()) event.preventDefault() })
  if (process.env.ELECTRON_RENDERER_URL) void win.loadURL(process.env.ELECTRON_RENDERER_URL)
  else void win.loadFile(join(import.meta.dirname, '../renderer/index.html'))
  return win
}
function openFiles(paths: string[]): void {
  for (const path of paths) {
    if (!app.isReady()) earlyFiles.push(path)
    else openInWindow(BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0] ?? createWindow(), path)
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
  app.on('before-quit', event => {
    if (quitApproved) return
    event.preventDefault()
    if (quitting) return
    quitting = true
    void (async () => {
      for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed() && !await confirmDiscard(win)) { quitting = false; return }
      quitApproved = true; bypassAllClose(); app.quit()
    })().catch(() => { quitting = false })
  })
  void app.whenReady().then(async () => {
    registerClaudeIpc()
    registerFileIpc(createWindow)
    await loadRecentFiles(() => installMenu(createWindow))
    installMenu(createWindow)
    const win = createWindow()
    for (const path of [...argvFiles(process.argv), ...earlyFiles.splice(0)]) openInWindow(win, path)
    app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) createWindow() })
  })
  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit() })
}
