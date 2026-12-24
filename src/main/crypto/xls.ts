/**
 * Password-protected .xls files: RC4 as Excel 97-2000 used it (MD5, 40 bits) and Excel 2002 and later
 * (SHA-1, up to 128 bits). Only for reading; both are weak, and nothing is ever written with them.
 */
import { createHash, timingSafeEqual } from 'node:crypto'
import { buildCfb, Cfb, isCfb } from '../../core/io/cfb'
import { utf16 } from '../../core/crypto/passwords'
import { hasFilePass } from '../../core/io/foreign/detect'
import { damaged, DecryptError, WRONG } from './office'

const BLOCK = 1024, FILEPASS = 0x2f, BOUNDSHEET = 0x85
/** Records Excel leaves readable. */
const PLAIN = new Set([0x809, FILEPASS, 0xe1, 0x194, 0x195, 0x196, 0x138])
const md5 = (...p: Uint8Array[]) => digest('md5', p), sha1 = (...p: Uint8Array[]) => digest('sha1', p)
function digest(name: string, parts: Uint8Array[]): Buffer { const h = createHash(name); for (const p of parts) h.update(p); return h.digest() }
const le32 = (n: number) => { const b = Buffer.alloc(4); b.writeUInt32LE(n >>> 0); return b }

/** The RC4 key stream. (OpenSSL 3 no longer has RC4, and what Electron has depends on its version.) */
class Rc4 {
  private s = Uint8Array.from({ length: 256 }, (_, i) => i)
  private i = 0
  private j = 0
  constructor(key: Uint8Array) {
    for (let i = 0, j = 0; i < 256; i++) { j = (j + this.s[i] + key[i % key.length]) & 255; [this.s[i], this.s[j]] = [this.s[j], this.s[i]] }
  }
  apply(b: Uint8Array): Uint8Array {
    const s = this.s, out = new Uint8Array(b.length)
    for (let n = 0; n < b.length; n++) {
      const i = (this.i = (this.i + 1) & 255), a = s[i], j = (this.j = (this.j + a) & 255), c = s[j]
      s[i] = c; s[j] = a
      out[n] = b[n] ^ s[(a + c) & 255]
    }
    return out
  }
}

export function isEncryptedXls(bytes: Uint8Array): boolean {
  if (!isCfb(bytes)) return false
  try { const c = new Cfb(bytes); return hasFilePass(c.stream('Workbook') ?? c.stream('Book') ?? new Uint8Array(0)) } catch { return false }
}

/** The same file without its encryption; throws DecryptError. */
export function decryptXls(bytes: Uint8Array, password: string): Uint8Array {
  let cfb: Cfb, name: string, stream: Uint8Array
  try { cfb = new Cfb(bytes); name = cfb.has('Workbook') ? 'Workbook' : 'Book'; stream = cfb.stream(name) ?? new Uint8Array(0) } catch { throw damaged() }
  const v = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  /** [place of the record, its number, its size]. */
  function* walk(): Generator<[number, number, number]> { for (let at = 0; at + 4 <= stream.length;) { const id = v.getUint16(at, true), size = v.getUint16(at + 2, true); yield [at, id, size]; at += 4 + size } }
  let info: Uint8Array | undefined, pass = 0
  for (const [at, id, size] of walk()) if (id === FILEPASS) { info = stream.subarray(at + 4, at + 4 + size); pass = at; break }
  if (!info || info.length < 6) throw damaged()
  const keyOf = keys(info, password), out = new Uint8Array(stream.length)
  for (let at = 0, n = 0; at < stream.length; at += BLOCK, n++) out.set(new Rc4(keyOf(n)).apply(stream.subarray(at, at + BLOCK)), at)
  // The places of records are readable, and so are a few whole ones.
  for (const [at, id, size] of walk()) {
    const plain = PLAIN.has(id) ? 4 + size : id === BOUNDSHEET ? 8 : 4
    out.set(stream.subarray(at, at + plain), at)
  }
  // No longer encrypted: a record number that means nothing.
  out[pass] = 0xff; out[pass + 1] = 0x0f
  const others = cfb.names().filter((n) => n !== name.toLowerCase() && n.startsWith('_vba_project_cur/')).map((path) => ({ path, data: cfb.stream(path)! }))
  return new Uint8Array(Buffer.concat(buildCfb([{ path: name, data: out }, ...others])))
}

/** Checks the password; the key of each block. */
function keys(info: Uint8Array, password: string): (block: number) => Uint8Array {
  const v = new DataView(info.buffer, info.byteOffset, info.byteLength), text = utf16(password)
  const old = () => new DecryptError('unsupported', 'This workbook uses the password protection of Excel 95, which Mythra Ledger cannot open. Save it as .xlsx in Excel first.')
  if (v.getUint16(0, true) !== 1) throw old()
  const major = v.getUint16(2, true), minor = v.getUint16(4, true), body = info.subarray(6)
  const check = (keyOf: (n: number) => Uint8Array, verifier: Uint8Array, hash: Uint8Array, hashOf: (b: Uint8Array) => Buffer) => {
    const rc4 = new Rc4(keyOf(0)), plain = rc4.apply(verifier), stored = rc4.apply(hash), actual = hashOf(plain)
    if (stored.length < actual.length || !timingSafeEqual(actual, stored.subarray(0, actual.length))) throw new DecryptError('password', WRONG)
    return keyOf
  }
  if (major === 1 && minor === 1) {
    if (body.length < 48) throw damaged()
    const salt = body.subarray(0, 16), first = md5(text).subarray(0, 5), mixed = md5(...Array.from({ length: 16 }, () => [first, salt]).flat()).subarray(0, 5)
    return check((n) => md5(mixed, le32(n)), body.subarray(16, 32), body.subarray(32, 48), (b) => md5(b))
  }
  if (minor !== 2 || major < 2 || major > 4) throw old()
  const headerSize = body.length >= 8 ? v.getUint32(10, true) : 0, at = 8 + headerSize
  if (headerSize < 32 || at + 60 > body.length) throw damaged()
  const algorithm = v.getUint32(14 + 8, true), bits = v.getUint32(14 + 16, true) || 40
  if (algorithm !== 0x6801 || bits % 8 || bits < 40 || bits > 128) throw old()
  const salt = body.subarray(at + 4, at + 20), base = sha1(salt, text), size = bits / 8
  const keyOf = (n: number) => { const k = sha1(base, le32(n)).subarray(0, size); return size === 5 ? Buffer.concat([k, Buffer.alloc(11)]) : k }
  return check(keyOf, body.subarray(at + 20, at + 36), body.subarray(at + 40, at + 60), (b) => sha1(b))
}
