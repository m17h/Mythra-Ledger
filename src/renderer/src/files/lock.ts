/**
 * Password-encrypted workbooks. The password itself is in the main process (main/locks.ts); here a
 * document only has the id of its lock, which goes along with everything that writes the document.
 */
import type { Workbook } from '@core/model/workbook'
import { isCfb } from '@core/io/cfb'
import { fileKind } from '@core/io/foreign/detect'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { isDocumentLoading } from './loadingState'

const locks = new WeakMap<Workbook, string>()
const security = () => window.api?.security

/** Last argument of the writing calls: nothing for ordinary documents. */
export const lockArg = (wb: Workbook): [] | [string] => { const id = locks.get(wb); return id ? [id] : [] }
export const isEncrypted = (wb: Workbook): boolean => locks.has(wb)

const RELEASE_MS = 60_000
/** Main forgets a password once its document has not been shown for a while (a cancelled open brings it back). */
function releaseLater(wb: Workbook, lock: string): void {
  setTimeout(() => {
    const now = useDoc.getState().workbook
    if (now === wb || locks.get(now) === lock) return
    if (isDocumentLoading()) return releaseLater(wb, lock)
    security()?.release?.(lock)
  }, RELEASE_MS)
}
let watching = false
function tellMain(): void {
  if (!watching) {
    watching = true
    useDoc.subscribe((s, prev) => {
      if (s.workbook === prev.workbook) return
      const old = locks.get(prev.workbook)
      security()?.setCurrent?.(locks.get(s.workbook) ?? null)
      if (old) releaseLater(prev.workbook, old)
    })
  }
  security()?.setCurrent?.(locks.get(useDoc.getState().workbook) ?? null)
}

/** The document is written with this lock from now on (undefined: in the clear). */
export function setLock(wb: Workbook, lock: string | undefined): void {
  const old = locks.get(wb)
  if (old === lock) return
  if (lock) locks.set(wb, lock)
  else locks.delete(wb)
  tellMain()
  if (old) security()?.release?.(old)
}

/** `to` takes the place of `from` in the window: it stays locked until whoever opened it says otherwise. */
export function carryLock(from: Workbook, to: Workbook): void {
  const lock = locks.get(from)
  if (!lock || from === to) return
  locks.set(to, lock)
  tellMain()
}

export interface Unlocked { bytes: Uint8Array; journal: string; lock?: string }
/** An encrypted OOXML file or old workbook, or a recovery copy whose journal is encrypted. */
const needsPassword = (bytes: Uint8Array, journal: string): boolean => journal.startsWith('~') || (isCfb(bytes) && (hasPackage(bytes) || fileKind(bytes) === 'encrypted'))
/** "EncryptedPackage" in the directory: enough to tell it from an .xls file. */
function hasPackage(bytes: Uint8Array): boolean {
  const name = [...'EncryptedPackage'].flatMap((c) => [c.charCodeAt(0), 0])
  outer: for (let at = 512; at + 128 <= bytes.length; at += 128) {
    for (let i = 0; i < name.length; i++) if (bytes[at + i] !== name[i]) continue outer
    return true
  }
  return false
}

/** Excel encrypts with this one when a workbook is protected but no password to open it was chosen. */
const NO_PASSWORD = 'VelvetSweatshop'

/** Asks for the password of an encrypted file until it is right. Null when the user gives up. */
export async function unlock(bytes: Uint8Array, name: string, journal = ''): Promise<Unlocked | null> {
  if (!needsPassword(bytes, journal)) return { bytes, journal }
  const api = security()
  if (!api?.decrypt) throw new Error('This file is encrypted and cannot be opened here.')
  if (!journal.startsWith('~')) {
    const r = await api.decrypt(bytes, NO_PASSWORD, journal)
    // Encrypted in name only: it opens like any file and stays without a password.
    if ('lock' in r) { api.release?.(r.lock); return { bytes: r.bytes, journal } }
    if (r.failure !== 'password') throw new Error(r.message)
  }
  return new Promise((resolve, reject) => {
    useUi.getState().openDialog({
      type: 'password', title: 'Password', message: `“${name}” is protected.`,
      submit: async (password) => {
        const r = await api.decrypt(bytes, password, journal)
        if ('lock' in r) return resolve(r)
        if (r.failure === 'password') throw new Error(r.message)
        // No password will help.
        reject(new Error(r.message))
      },
      onCancel: () => resolve(null)
    })
  })
}

/** File > Info > Encrypt with Password; '' takes the encryption away. Written with the next save. */
export async function encryptWith(wb: Workbook, password: string): Promise<void> {
  const api = security()
  if (!api?.lock) throw new Error('Encryption is not available here.')
  setLock(wb, password ? await api.lock(password) : undefined)
  useDoc.getState().markUnsaved()
}

/** Formats that cannot be encrypted: ask before the contents go to disk readable. */
export async function confirmPlain(wb: Workbook, what: string): Promise<boolean> {
  if (!isEncrypted(wb)) return true
  const b = await useUi.getState().showMessage('Save without encryption?', `This workbook is encrypted with a password. ${what} cannot be: anyone who gets the file can read it.`, ['Save Without Encryption', 'Cancel'])
  return b === 'Save Without Encryption'
}
