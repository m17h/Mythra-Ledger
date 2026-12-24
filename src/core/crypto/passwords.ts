/**
 * Passwords of sheet and workbook protection, as Excel stores them (ECMA-376 part 1, 18.2.29 and
 * 18.3.1.85). They stop accidental edits and are no encryption. Nothing here keeps or logs a password:
 * a dialog turns it into a proof (the hash the file would hold), and only that reaches the document.
 */
import type { PasswordCheck } from '../model/types'

export type HashName = 'SHA-1' | 'SHA-256' | 'SHA-384' | 'SHA-512'
/** H(salt + text), then `spin` times H(hash + counter). */
export type SpinHash = (name: HashName, salt: Uint8Array, text: Uint8Array, spin: number) => Promise<Uint8Array>

export const WRONG_PASSWORD = 'The password you supplied is not correct. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.'
export const MAX_SPIN = 10_000_000
export const DEFAULT_SPIN = 100_000
/** Longest password Excel accepts. */
export const MAX_PASSWORD = 255

const NAMES: Record<string, HashName> = { SHA1: 'SHA-1', SHA256: 'SHA-256', SHA384: 'SHA-384', SHA512: 'SHA-512' }
/** The platform's name of an algorithm as files spell it ("SHA-512", "SHA512"), or null when it cannot be checked. */
export const hashName = (algorithm: string): HashName | null => NAMES[algorithm.toUpperCase().replace(/[^A-Z0-9]/g, '')] ?? null

export function utf16(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i)
    out[2 * i] = c & 255
    out[2 * i + 1] = c >> 8
  }
  return out
}
export const toBase64 = (b: Uint8Array): string => {
  let s = ''
  for (const x of b) s += String.fromCharCode(x)
  return btoa(s)
}
export const fromBase64 = (s: string): Uint8Array<ArrayBuffer> => Uint8Array.from(atob(s), (c) => c.charCodeAt(0))

const webCrypto: SpinHash = async (name, salt, text, spin) => {
  const first = new Uint8Array(salt.length + text.length)
  first.set(salt)
  first.set(text, salt.length)
  let hash = new Uint8Array(await crypto.subtle.digest(name, first))
  const next = new Uint8Array(hash.length + 4), counter = new DataView(next.buffer)
  for (let i = 0; i < spin; i++) {
    next.set(hash)
    counter.setUint32(hash.length, i, true)
    hash = new Uint8Array(await crypto.subtle.digest(name, next))
  }
  return hash
}
let spinHash: SpinHash = webCrypto
/** The app hashes in its main process, which is many times faster than one WebCrypto call per round. */
export function useSpinHash(fn: SpinHash | null): void { spinHash = fn ?? webCrypto }

/** Excel's 16-bit hash of old files. Many passwords share one; it is only ever checked, never written for new ones. */
export function legacyHash(password: string): string {
  let h = 0
  const turn = () => { h = ((h >> 14) & 1) | ((h << 1) & 0x7fff) }
  for (let i = password.length - 1; i >= 0; i--) {
    turn()
    h ^= password.charCodeAt(i) & 255
  }
  turn()
  return (h ^ password.length ^ 0xce4b).toString(16).toUpperCase().padStart(4, '0')
}

export class UnknownAlgorithmError extends Error {
  constructor(algorithm: string) {
    super(`This password was stored in a way Mythra Ledger cannot check (${algorithm.slice(0, 40)}), so the protection can only be removed in the program that made it.`)
    this.name = 'UnknownAlgorithmError'
  }
}

/** What `password` hashes to under the settings of `check`; compare with `proves`. */
export async function passwordProof(check: PasswordCheck, password: string): Promise<string> {
  if ('legacy' in check) return legacyHash(password)
  const name = hashName(check.algorithm), spin = check.spin ?? 0
  if (!name || !(spin >= 0 && spin <= MAX_SPIN)) throw new UnknownAlgorithmError(check.algorithm)
  let salt: Uint8Array
  try { salt = fromBase64(check.salt ?? '') } catch { throw new UnknownAlgorithmError(check.algorithm) }
  return toBase64(await spinHash(name, salt, utf16(password), spin))
}

export function proves(check: PasswordCheck, proof: string | undefined): boolean {
  if (proof === undefined) return false
  if ('legacy' in check) return check.legacy.toUpperCase().padStart(4, '0') === proof.toUpperCase()
  return !!check.hash && check.hash === proof
}

/** For a new password: SHA-512 with a fresh random salt, as Excel writes it. */
export async function newPasswordCheck(password: string): Promise<PasswordCheck> {
  const salt = crypto.getRandomValues(new Uint8Array(16))
  const check = { algorithm: 'SHA-512', salt: toBase64(salt), spin: DEFAULT_SPIN, hash: '' }
  return { ...check, hash: await passwordProof(check, password) }
}
