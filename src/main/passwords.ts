/** IPC for hashing passwords: many rounds, done here so that the window stays responsive. Nothing is kept or logged. */
import { ipcMain } from 'electron'
import { spinHash } from './crypto/spin'
import { ipcOwner } from './security'

export function registerPasswordIpc(): void {
  ipcMain.handle('security:hash', async (event, name: unknown, salt: unknown, text: unknown, spin: unknown): Promise<Uint8Array> => {
    ipcOwner(event)
    if (typeof name !== 'string' || !(salt instanceof Uint8Array) || salt.length > 1024 || !(text instanceof Uint8Array) || text.length > 1024 || typeof spin !== 'number') throw new Error('Unsupported password hash')
    return spinHash(name, salt, text, spin)
  })
}
