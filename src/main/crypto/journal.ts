/**
 * AutoRecover journal batches of a password-encrypted workbook: AES-256-GCM with a key derived from the
 * document's password (scrypt). Each line stands alone: "~salt.iv.data" in base64. Recovery needs the password.
 */
import { createCipheriv, createDecipheriv, randomBytes, scrypt } from 'node:crypto'
import { deflateRawSync, inflateRawSync } from 'node:zlib'
import { DecryptError, WRONG } from './office'

export interface JournalKey { salt: Buffer; key: Buffer }
const derive = (password: string, salt: Buffer): Promise<Buffer> => new Promise((resolve, reject) =>
  scrypt(password, salt, 32, { N: 1 << 15, r: 8, p: 1, maxmem: 64 << 20 }, (e, key) => (e ? reject(e) : resolve(key))))
export const newJournalKey = async (password: string): Promise<JournalKey> => { const salt = randomBytes(16); return { salt, key: await derive(password, salt) } }

const MAX_BATCH = 256 << 20
const TAG = 16

export function sealJournal(text: string, k: JournalKey): string {
  const iv = randomBytes(12), c = createCipheriv('aes-256-gcm', k.key, iv)
  const data = Buffer.concat([c.update(deflateRawSync(Buffer.from(text, 'utf8'))), c.final(), c.getAuthTag()])
  return `~${k.salt.toString('base64')}.${iv.toString('base64')}.${data.toString('base64')}\n`
}
export const isSealed = (journal: string): boolean => journal.startsWith('~')

/** The journal text; what follows a torn last line is dropped, as for a plain journal. */
export async function openJournal(sealed: string, password: string): Promise<string> {
  const keys = new Map<string, Buffer>(), out: string[] = []
  for (const line of sealed.split('\n')) {
    const [salt, iv, data] = line.slice(1).split('.')
    if (!isSealed(line) || !salt || !iv || !data) break
    let key = keys.get(salt)
    if (!key) {
      if (keys.size > 64) break
      keys.set(salt, (key = await derive(password, Buffer.from(salt, 'base64'))))
    }
    const raw = Buffer.from(data, 'base64')
    try {
      const d = createDecipheriv('aes-256-gcm', key, Buffer.from(iv, 'base64'))
      d.setAuthTag(raw.subarray(raw.length - TAG))
      out.push(inflateRawSync(Buffer.concat([d.update(raw.subarray(0, raw.length - TAG)), d.final()]), { maxOutputLength: MAX_BATCH }).toString('utf8'))
    } catch {
      if (!out.length) throw new DecryptError('password', WRONG)
      break
    }
  }
  return out.join('')
}
