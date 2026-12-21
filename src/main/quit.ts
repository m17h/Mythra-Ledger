import { app, BrowserWindow, ipcMain } from 'electron'
import { bypassAllClose, confirmDiscard, validateDiscardApproval } from './io/session'
import { isQuitPending, setApprovedQuitAction, setQuitPending, takeApprovedQuitAction } from './quitState'
import { ipcOwner } from './security'

/** Keep Electron's quit sequence cancelled until every document has consented. */
export function registerQuitHandler(): void {
  let checking = false
  let approved = false
  ipcMain.handle('app:quit-pending', event => { ipcOwner(event); return isQuitPending() })
  const broadcast = (pending: boolean) => {
    setQuitPending(pending)
    for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed()) win.webContents.send('app:quit-pending', pending)
  }
  app.on('before-quit', event => {
    if (approved) return
    event.preventDefault()
    if (checking) return
    checking = true
    broadcast(true)
    void (async () => {
      const consented = new Set<BrowserWindow>()
      for (;;) {
        const windows = BrowserWindow.getAllWindows().filter(w => !w.isDestroyed())
        for (const win of windows) {
          if (!win.isDestroyed() && !consented.has(win)) {
            if (!await confirmDiscard(win)) return
            consented.add(win)
          }
        }
        // Confirmation of a later window can run an event loop for arbitrarily long.
        // Re-query every document, including editor/host barriers, before trusting consent.
        let stable = true
        for (const win of windows) if (!win.isDestroyed() && !await validateDiscardApproval(win)) { stable = false; consented.delete(win) }
        const current = BrowserWindow.getAllWindows().filter(w => !w.isDestroyed())
        if (stable && current.length === windows.length && current.every(w => windows.includes(w))) break
      }
      approved = true
      bypassAllClose()
      // e.g. install a downloaded update and relaunch (src/main/updater.ts); otherwise just quit.
      const action = takeApprovedQuitAction()
      if (!action) { app.quit(); return }
      try { action() } catch (error) { console.error('Quit action failed:', error); app.quit() }
    })().catch(error => console.error('Could not close documents:', error)).finally(() => {
      checking = false
      if (!approved) { setApprovedQuitAction(undefined); broadcast(false) }
    })
  })
}
