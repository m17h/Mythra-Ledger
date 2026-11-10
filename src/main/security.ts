import { BrowserWindow, type IpcMainEvent, type IpcMainInvokeEvent } from 'electron'
import { fileURLToPath } from 'node:url'
import { resolve } from 'node:path'

/** Only our top-level application document may use the privileged preload APIs. */
export function ipcOwner(event: IpcMainEvent | IpcMainInvokeEvent): BrowserWindow {
  const win = BrowserWindow.fromWebContents(event.sender)
  if (!win || event.sender.isDestroyed() || !event.senderFrame || event.senderFrame !== event.sender.mainFrame) throw new Error('Untrusted IPC sender')
  const url = new URL(event.senderFrame.url)
  const dev = process.env.ELECTRON_RENDERER_URL
  if (dev) {
    const expected = new URL(dev)
    if (url.origin !== expected.origin || url.pathname !== expected.pathname) throw new Error('Untrusted IPC sender')
  } else if (url.protocol !== 'file:' || resolve(fileURLToPath(url)) !== resolve(import.meta.dirname, '../renderer/index.html')) {
    throw new Error('Untrusted IPC sender')
  }
  return win
}
