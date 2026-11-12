import { app, BrowserWindow, type IpcMainEvent, type IpcMainInvokeEvent } from 'electron'
import { isRendererDocument } from '../shared/rendererPolicy'

/** Only our top-level application document may use the privileged preload APIs. */
export function ipcOwner(event: IpcMainEvent | IpcMainInvokeEvent): BrowserWindow {
  const win = BrowserWindow.fromWebContents(event.sender)
  if (!win || event.sender.isDestroyed() || !event.senderFrame || event.senderFrame !== event.sender.mainFrame) throw new Error('Untrusted IPC sender')
  if (!isRendererDocument(event.senderFrame.url, app.isPackaged ? undefined : process.env.ELECTRON_RENDERER_URL)) {
    throw new Error('Untrusted IPC sender')
  }
  return win
}
