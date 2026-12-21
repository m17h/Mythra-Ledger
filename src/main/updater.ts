import { app, BrowserWindow, dialog, ipcMain, type MessageBoxOptions } from 'electron'
import type { AppUpdater, UpdateInfo } from 'electron-updater'
import { isQuitPending, setApprovedQuitAction } from './quitState'
import { ipcOwner } from './security'

/**
 * In-app updates from the GitHub releases of m17h/Mythra-Ledger (electron-builder's `publish`
 * config writes app-update.yml into the package). Mythra Work installs and updates the app from the
 * same releases, so both always agree on the latest version.
 *
 * Updates download in the background; the user is asked to restart once one is ready. "Restart Now"
 * goes through the normal quit sequence, so every unsaved workbook asks first; "Later" installs it
 * when the app quits. Only packaged builds update.
 */
const FIRST_CHECK_MS = 1_000
const CHECK_EVERY_MS = 6 * 60 * 60 * 1000

let updater: AppUpdater | undefined
let checking = false
let downloaded: UpdateInfo | undefined
let promptedFor: string | undefined
let downloading: string | undefined

async function load(): Promise<AppUpdater> {
  if (updater) return updater
  // Loaded lazily: dev runs and tests never touch the updater.
  // electron-updater is CommonJS and defines autoUpdater as a lazy getter, which Node's ESM interop
  // can't see as a named export: read it from the default (module.exports) object.
  const mod = await import('electron-updater') as typeof import('electron-updater') & { default?: typeof import('electron-updater') }
  const autoUpdater = mod.default?.autoUpdater ?? mod.autoUpdater
  autoUpdater.autoDownload = true
  autoUpdater.autoInstallOnAppQuit = true
  autoUpdater.allowPrerelease = false
  autoUpdater.on('download-progress', () => { /* quiet: the user is told when it's ready */ })
  autoUpdater.on('update-available', info => { downloading = info.version })
  autoUpdater.on('update-downloaded', info => {
    downloading = undefined
    downloaded = info
    if (promptedFor !== info.version) void promptRestart(info)
  })
  autoUpdater.on('error', error => { downloading = undefined; console.error('Update error:', error) })
  updater = autoUpdater
  return autoUpdater
}

function show(options: MessageBoxOptions): Promise<Electron.MessageBoxReturnValue> {
  const parent = BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows().find(w => !w.isDestroyed() && w.isVisible())
  return parent ? dialog.showMessageBox(parent, options) : dialog.showMessageBox(options)
}

async function promptRestart(info: UpdateInfo): Promise<void> {
  if (isQuitPending()) return
  promptedFor = info.version
  const { response } = await show({
    type: 'info', buttons: ['Restart Now', 'Later'], defaultId: 0, cancelId: 1, noLink: true,
    title: 'Update ready',
    message: `Mythra Ledger ${info.version} is ready to install.`,
    detail: 'Restart now to finish updating. Workbooks with unsaved changes will ask to be saved first.\n\nIf you choose Later, the update installs the next time you quit Mythra Ledger.'
  })
  if (response === 0) restartToInstall()
}

/** Quit through the normal unsaved-changes checks, then let the updater install and relaunch. */
function restartToInstall(): void {
  if (!updater || isQuitPending()) return
  const target = updater
  setApprovedQuitAction(() => target.quitAndInstall(false, true))
  app.quit()
}

async function check(interactive: boolean): Promise<void> {
  if (!app.isPackaged) {
    if (interactive) await show({ type: 'info', message: 'Updates are only available in the installed app.', buttons: ['OK'] })
    return
  }
  if (downloaded) { if (interactive) await promptRestart(downloaded); return }
  if (checking) return
  if (interactive && downloading) {
    await show({ type: 'info', buttons: ['OK'], message: `Mythra Ledger ${downloading} is downloading.`, detail: 'You\'ll be asked to restart when it\'s ready.' })
    return
  }
  checking = true
  try {
    const u = await load()
    const result = await u.checkForUpdates()
    const available = result?.isUpdateAvailable ? result.updateInfo.version : undefined
    if (!interactive) return
    if (available) {
      await show({ type: 'info', buttons: ['OK'], message: `Mythra Ledger ${available} is available.`, detail: 'It\'s downloading now. You\'ll be asked to restart when it\'s ready.' })
    } else {
      await show({ type: 'info', buttons: ['OK'], message: 'Mythra Ledger is up to date.', detail: `You have version ${app.getVersion()}.` })
    }
  } catch (error) {
    console.error('Update check failed:', error)
    if (interactive) {
      await show({ type: 'warning', buttons: ['OK'], message: 'Couldn\'t check for updates.', detail: 'Check your internet connection and try again later. You can also update Mythra Ledger from Mythra Work.' })
    }
  } finally {
    checking = false
  }
}

/** Menu command and the Options page button: Check for Updates… */
export function checkForUpdatesInteractive(): Promise<void> { return check(true) }

export function registerUpdateIpc(): void {
  ipcMain.handle('app:version', event => { ipcOwner(event); return app.getVersion() })
  ipcMain.handle('app:check-updates', event => { ipcOwner(event); return checkForUpdatesInteractive() })
}

/** Background checks: shortly after launch, then every few hours. */
export function startUpdateChecks(): void {
  if (!app.isPackaged || process.env.MYTHRA_LEDGER_DISABLE_UPDATES === '1') return
  setTimeout(() => {
    void check(false)
    setInterval(() => { void check(false) }, CHECK_EVERY_MS).unref?.()
  }, FIRST_CHECK_MS).unref?.()
}
