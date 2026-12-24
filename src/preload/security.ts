import { ipcRenderer } from 'electron'

export type Decrypted = { bytes: Uint8Array; journal: string; lock: string } | { failure: 'password' | 'unsupported' | 'damaged'; message: string }

export const securityApi = {
  /** H(salt + text), then `spin` more rounds: how files keep protection passwords (core/crypto/passwords.ts). */
  hash: (name: string, salt: Uint8Array, text: Uint8Array, spin: number): Promise<Uint8Array> => ipcRenderer.invoke('security:hash', name, salt, text, spin),
  /** Opens an encrypted file (or recovery copy). `lock` stands for its password in later saves; main keeps the password. */
  decrypt: (bytes: Uint8Array, password: string, journal?: string): Promise<Decrypted> => ipcRenderer.invoke('security:decrypt', bytes, password, journal),
  /** A lock for a new password. */
  lock: (password: string): Promise<string> => ipcRenderer.invoke('security:lock', password),
  /** The lock of the document now shown (null: not encrypted). Main then refuses to write it without one. */
  setCurrent: (lock: string | null): void => ipcRenderer.send('security:current', lock),
  release: (lock: string): void => ipcRenderer.send('security:release', lock)
}
