/** Password hashing with many rounds, off the UI thread and in slices so the main process stays responsive. */
import { createHash } from 'node:crypto'

const NAMES: Record<string, string> = { 'SHA-1': 'sha1', 'SHA-256': 'sha256', 'SHA-384': 'sha384', 'SHA-512': 'sha512' }
const MAX_SPIN = 10_000_000
const SLICE_MS = 8

/** H(salt + text), then `spin` times H(hash + i), or H(i + hash) as file encryption does it. */
export async function spinHash(name: string, salt: Uint8Array, text: Uint8Array, spin: number, counterFirst = false): Promise<Uint8Array> {
  const algorithm = Object.hasOwn(NAMES, name) ? NAMES[name] : undefined
  if (!algorithm || !Number.isInteger(spin) || spin < 0 || spin > MAX_SPIN) throw new Error('Unsupported password hash')
  let hash = createHash(algorithm).update(salt).update(text).digest()
  const next = Buffer.alloc(hash.length + 4), at = counterFirst ? 4 : 0, counter = counterFirst ? 0 : hash.length
  let until = performance.now() + SLICE_MS
  for (let i = 0; i < spin; i++) {
    hash.copy(next, at)
    next.writeUInt32LE(i, counter)
    hash = createHash(algorithm).update(next).digest()
    if (i % 512 === 511 && performance.now() > until) {
      await new Promise((resolve) => setImmediate(resolve))
      until = performance.now() + SLICE_MS
    }
  }
  return new Uint8Array(hash)
}
