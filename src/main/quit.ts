import { app, BrowserWindow } from 'electron'
import { bypassAllClose, confirmDiscard } from './io/session'

/** Keep Electron's quit sequence cancelled until every document has consented. */
export function registerQuitHandler(): void {
  let checking = false
  let approved = false
  app.on('before-quit', event => {
    if (approved) return
    event.preventDefault()
    if (checking) return
    checking = true
    void (async () => {
      for (const win of BrowserWindow.getAllWindows()) {
        if (!win.isDestroyed() && !await confirmDiscard(win)) return
      }
      approved = true
      bypassAllClose()
      app.quit()
    })().catch(error => console.error('Could not close documents:', error)).finally(() => { checking = false })
  })
}
