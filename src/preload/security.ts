import { ipcRenderer } from 'electron'

export const securityApi = {
  /** H(salt + text), then `spin` more rounds: how files keep protection passwords (core/crypto/passwords.ts). */
  hash: (name: string, salt: Uint8Array, text: Uint8Array, spin: number): Promise<Uint8Array> => ipcRenderer.invoke('security:hash', name, salt, text, spin)
}
