/** IPC around passwords: hashing (many rounds, so not in the window) and opening encrypted files. Nothing is stored or logged. */
import { ipcMain } from 'electron'
import { MAX_PASSWORD } from '../core/crypto/passwords'
import { isSealed, openJournal } from './crypto/journal'
import { decryptPackage, DecryptError, isEncryptedFile, type DecryptFailure } from './crypto/office'
import { spinHash } from './crypto/spin'
import { decryptXls, isEncryptedXls } from './crypto/xls'
import { documentLocks } from './locks'
import { ipcOwner } from './security'

export type Decrypted = { bytes: Uint8Array; journal: string; lock: string } | { failure: DecryptFailure; message: string }

export function registerPasswordIpc(): void {
  ipcMain.handle('security:hash', async (event, name: unknown, salt: unknown, text: unknown, spin: unknown): Promise<Uint8Array> => {
    ipcOwner(event)
    if (typeof name !== 'string' || !(salt instanceof Uint8Array) || salt.length > 1024 || !(text instanceof Uint8Array) || text.length > 1024 || typeof spin !== 'number') throw new Error('Unsupported password hash')
    return spinHash(name, salt, text, spin)
  })
  // Bytes the window has read (a file, or a recovery copy with its journal).
  ipcMain.handle('security:decrypt', async (event, bytes: unknown, password: unknown, journal: unknown): Promise<Decrypted> => {
    const win = ipcOwner(event)
    if (!(bytes instanceof Uint8Array) || typeof password !== 'string' || password.length > MAX_PASSWORD) throw new Error('Expected a file and a password')
    try {
      const sealed = typeof journal === 'string' ? journal : ''
      const plain = isEncryptedFile(bytes) ? await decryptPackage(bytes, password) : isEncryptedXls(bytes) ? decryptXls(bytes, password) : bytes
      return { bytes: plain, journal: isSealed(sealed) ? await openJournal(sealed, password) : sealed, lock: documentLocks.create(win.id, password) }
    } catch (error) {
      if (error instanceof DecryptError) return { failure: error.reason, message: error.message }
      throw error
    }
  })
  ipcMain.handle('security:lock', (event, password: unknown): string => documentLocks.create(ipcOwner(event).id, password))
  const listen = (channel: string, fn: (windowId: number, id: unknown) => void) => ipcMain.on(channel, (event, id: unknown) => {
    let windowId: number
    try { windowId = ipcOwner(event).id } catch { return }
    fn(windowId, id)
  })
  listen('security:current', (w, id) => documentLocks.setCurrent(w, id))
  listen('security:release', (w, id) => documentLocks.release(w, id))
}
