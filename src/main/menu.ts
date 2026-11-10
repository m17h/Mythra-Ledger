import { app, BrowserWindow, Menu, shell, type MenuItemConstructorOptions } from 'electron'
import { APP_COMMANDS, type AppCommand } from '../shared/appCommands'
import { commandInWindow, getRecentFiles, openInWindow } from './io/session'

const labels: Partial<Record<AppCommand, string>> = {
  'file.new': 'New Workbook', 'file.open': 'Open…', 'file.save': 'Save', 'file.saveAs': 'Save As…', 'file.exportCsv': 'Export CSV…', 'file.print': 'Print…', 'file.close': 'Close Window',
  'edit.pasteSpecial': 'Paste Special…', 'edit.pasteValues': 'Paste Values', 'edit.goTo': 'Go To…',
  'view.toggleClaude': 'Claude Panel', 'app.settings': 'Settings…', 'format.cells': 'Format Cells…', 'formulas.names': 'Name Manager…'
}
const accelerators: Partial<Record<AppCommand, string>> = {
  'file.new': 'CmdOrCtrl+N', 'file.open': 'CmdOrCtrl+O', 'file.save': 'CmdOrCtrl+S', 'file.saveAs': 'CmdOrCtrl+Shift+S', 'file.print': 'CmdOrCtrl+P', 'file.close': 'CmdOrCtrl+W',
  'edit.undo': 'CmdOrCtrl+Z', 'edit.redo': 'CmdOrCtrl+Shift+Z', 'edit.cut': 'CmdOrCtrl+X', 'edit.copy': 'CmdOrCtrl+C', 'edit.paste': 'CmdOrCtrl+V', 'edit.selectAll': 'CmdOrCtrl+A', 'edit.find': 'CmdOrCtrl+F', 'edit.replace': 'CmdOrCtrl+H', 'edit.goTo': 'CmdOrCtrl+G', 'edit.fillDown': 'CmdOrCtrl+D', 'edit.fillRight': 'CmdOrCtrl+R', 'edit.pasteValues': 'CmdOrCtrl+Shift+V',
  'format.bold': 'CmdOrCtrl+B', 'format.italic': 'CmdOrCtrl+I', 'format.underline': 'CmdOrCtrl+U', 'format.cells': 'CmdOrCtrl+1',
  'view.zoomIn': 'CmdOrCtrl+Plus', 'view.zoomOut': 'CmdOrCtrl+-', 'view.zoomReset': 'CmdOrCtrl+0', 'formulas.recalc': 'F9', 'app.settings': 'CmdOrCtrl+,'
}
/** No edit roles: menu clicks and platform-consumed accelerators have one route.
 * UI MUST check focused editable elements before grid actions. On Windows/Linux
 * registerAccelerator:false lets standard edit keydowns reach the renderer.
 * On macOS a consumed menu equivalent arrives ONLY as app:command; dispatch
 * native input editing there. Never run a grid action as well as text editing.
 */
export function sendCommand(command: AppCommand): void {
  BrowserWindow.getFocusedWindow()?.webContents.send('app:command', command)
}
function item(command: AppCommand, createWindow?: () => BrowserWindow): MenuItemConstructorOptions {
  const word = command.split('.')[1].replace(/([a-z])([A-Z])/g, '$1 $2')
  const standardEdit = ['edit.undo', 'edit.redo', 'edit.cut', 'edit.copy', 'edit.paste', 'edit.selectAll'].includes(command)
  return { id: `cellar:${command}`, label: labels[command] ?? word[0].toUpperCase() + word.slice(1), accelerator: accelerators[command], registerAccelerator: process.platform === 'darwin' || !standardEdit, click: () => {
    if (command === 'file.new' && createWindow) { createWindow(); return }
    const win = BrowserWindow.getFocusedWindow() ?? (command === 'file.open' ? createWindow?.() : undefined)
    if (win) commandInWindow(win, command)
  } }
}
let watchingWindows = false
function updateEnabled(): void {
  const menu = Menu.getApplicationMenu(), focused = Boolean(BrowserWindow.getFocusedWindow())
  for (const command of APP_COMMANDS) {
    const entry = menu?.getMenuItemById(`cellar:${command}`)
    if (entry) entry.enabled = focused || command === 'file.new' || command === 'file.open'
  }
}
export function installMenu(createWindow: () => BrowserWindow): void {
  const group = (prefix: string) => APP_COMMANDS.filter(c => c.startsWith(prefix + '.')).map(command => item(command, createWindow))
  const recent = getRecentFiles(), file = group('file')
  file.splice(2, 0, { label: 'Open Recent', submenu: recent.length ? recent.map(path => ({ label: path, click: () => openInWindow(BrowserWindow.getFocusedWindow() ?? createWindow(), path) })) : [{ label: 'No Recent Files', enabled: false }] }, { type: 'separator' })
  const template: MenuItemConstructorOptions[] = []
  if (process.platform === 'darwin') template.push({ label: app.name, submenu: [{ role: 'about' }, { type: 'separator' }, item('app.settings'), { type: 'separator' }, { role: 'services' }, { type: 'separator' }, { role: 'hide' }, { role: 'hideOthers' }, { role: 'unhide' }, { type: 'separator' }, { role: 'quit' }] })
  else file.push({ type: 'separator' }, { label: 'Exit', accelerator: 'Alt+F4', click: () => app.quit() })
  template.push({ label: 'File', submenu: file }, { label: 'Edit', submenu: [...group('edit'), ...(process.platform !== 'darwin' ? [{ type: 'separator' as const }, item('app.settings')] : [])] },
    { label: 'View', submenu: [...group('view'), { type: 'separator' }, { role: 'togglefullscreen' }, ...(app.isPackaged ? [] : [{ role: 'toggleDevTools' as const }])] },
    { label: 'Insert', submenu: group('insert') }, { label: 'Format', submenu: group('format') }, { label: 'Data', submenu: group('data') }, { label: 'Formulas', submenu: group('formulas') },
    { label: 'Window', submenu: [{ role: 'minimize' }, { role: 'zoom' }, ...(process.platform === 'darwin' ? [{ type: 'separator' as const }, { role: 'front' as const }] : []), { label: 'New Window', click: () => createWindow() }] },
    { label: 'Help', submenu: [{ label: 'Spreadsheet File Format Help', click: () => { void shell.openExternal('https://support.microsoft.com/excel') } }, { label: 'About Cellar', click: () => app.showAboutPanel() }] })
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
  updateEnabled()
  if (!watchingWindows) {
    watchingWindows = true
    app.on('browser-window-focus', updateEnabled)
    app.on('browser-window-blur', () => { setImmediate(updateEnabled) })
    app.on('browser-window-created', (_event, win) => win.on('closed', () => { setImmediate(updateEnabled) }))
  }
}
