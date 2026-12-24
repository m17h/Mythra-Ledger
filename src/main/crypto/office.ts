/**
 * Password-encrypted OOXML files (MS-OFFCRYPTO): opens Agile and Standard encryption, writes Agile
 * (AES-256-CBC, SHA-512, 100,000 rounds, HMAC). All ciphers, hashes and random bytes are node:crypto's.
 * Nothing here logs, stores or puts into an error message a password, a key or decrypted bytes.
 */
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto'
import { buildCfb, Cfb, isCfb } from '../../core/io/cfb'
import { utf16 } from '../../core/crypto/passwords'
import { spinHash } from './spin'

export type DecryptFailure = 'password' | 'unsupported' | 'damaged'
export class DecryptError extends Error {
  constructor(readonly reason: DecryptFailure, message: string) { super(message) }
}
export const WRONG = 'The password is not correct. Check that Caps Lock is off and that you use the right capital letters.'
export const damaged = () => new DecryptError('damaged', 'The file is damaged and cannot be opened.')
const unsupported = () => new DecryptError('unsupported', 'This file is encrypted in a way Mythra Ledger cannot open. Save it in Excel with a password again to use the current encryption.')

const SEGMENT = 4096
const HASHES: Record<string, { name: string; spin: string; size: number }> = {
  SHA1: { name: 'sha1', spin: 'SHA-1', size: 20 }, SHA256: { name: 'sha256', spin: 'SHA-256', size: 32 },
  SHA384: { name: 'sha384', spin: 'SHA-384', size: 48 }, SHA512: { name: 'sha512', spin: 'SHA-512', size: 64 }
}
const BLOCK = {
  verifier: Buffer.from('fea7d2763b4b9e79', 'hex'), verifierHash: Buffer.from('d7aa0f6d3061344e', 'hex'), key: Buffer.from('146e0be7abacd0d6', 'hex'),
  hmacKey: Buffer.from('5fb2ad010cb9e1f6', 'hex'), hmacValue: Buffer.from('a0677f02b22c8433', 'hex')
}
const le32 = (n: number) => { const b = Buffer.alloc(4); b.writeUInt32LE(n >>> 0); return b }
/** Cut to `size`, or filled up with 0x36. */
const fit = (b: Uint8Array, size: number) => (b.length >= size ? Buffer.from(b.subarray(0, size)) : Buffer.concat([b, Buffer.alloc(size - b.length, 0x36)]))
const pad = (b: Uint8Array, block = 16) => (b.length % block ? Buffer.concat([b, Buffer.alloc(block - (b.length % block))]) : Buffer.from(b))
const digest = (hash: string, ...parts: Uint8Array[]) => { const h = createHash(hash); for (const p of parts) h.update(p); return h.digest() }

function cbc(encrypt: boolean, key: Uint8Array, iv: Uint8Array, data: Uint8Array): Buffer {
  const c = (encrypt ? createCipheriv : createDecipheriv)(`aes-${key.length * 8}-cbc`, key, iv)
  c.setAutoPadding(false)
  return Buffer.concat([c.update(data), c.final()])
}
const breathe = () => new Promise<void>((resolve) => setImmediate(resolve))

// ----- opening ---------------------------------------------------------------------------------------

export const isEncryptedFile = (bytes: Uint8Array): boolean => {
  if (!isCfb(bytes)) return false
  try { const c = new Cfb(bytes); return c.has('EncryptionInfo') && c.has('EncryptedPackage') } catch { return false }
}

/** The OOXML package inside; throws DecryptError. */
export async function decryptPackage(bytes: Uint8Array, password: string): Promise<Uint8Array> {
  let info: Uint8Array | undefined, data: Uint8Array | undefined
  try {
    const c = new Cfb(bytes)
    info = c.stream('EncryptionInfo')
    data = c.stream('EncryptedPackage')
  } catch { throw damaged() }
  if (!info || info.length < 8 || !data || data.length < 8) throw damaged()
  const v = new DataView(info.buffer, info.byteOffset, info.byteLength), major = v.getUint16(0, true), minor = v.getUint16(2, true)
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength), size = dv.getUint32(0, true) + dv.getUint32(4, true) * 2 ** 32
  if (size > data.length - 8) throw damaged()
  if (major === 4 && minor === 4) return agile(new TextDecoder().decode(info.subarray(8)), data, size, password)
  if (minor === 2 && major >= 2 && major <= 4) return standard(info, data, size, password)
  throw unsupported()
}

interface Params { salt: Buffer; keyBytes: number; block: number; hash: (typeof HASHES)[string] }
function params(attrs: string): Params {
  const get = (k: string) => new RegExp(`(?:^|\\s)${k}\\s*=\\s*"([^"]*)"`).exec(attrs)?.[1] ?? ''
  const hash = HASHES[get('hashAlgorithm').replace('-', '')], bits = Number(get('keyBits')), block = Number(get('blockSize'))
  if (get('cipherAlgorithm') !== 'AES' || get('cipherChaining') !== 'ChainingModeCBC' || !hash || ![128, 192, 256].includes(bits) || block !== 16) throw unsupported()
  return { salt: base64(get('saltValue')), keyBytes: bits / 8, block, hash }
}
const base64 = (s: string) => { const b = Buffer.from(s, 'base64'); if (!b.length || b.length > 1024) throw damaged(); return b }

async function agile(xml: string, data: Uint8Array, size: number, password: string): Promise<Uint8Array> {
  const element = (name: string) => new RegExp(`<(?:\\w+:)?${name}\\b([^>]*)>`).exec(xml)?.[1]
  const keyData = element('keyData'), key = element('encryptedKey'), integrity = element('dataIntegrity')
  if (!keyData) throw damaged()
  // Only certificates can open it.
  if (!key) throw unsupported()
  const attr = (s: string, k: string) => base64(new RegExp(`(?:^|\\s)${k}\\s*=\\s*"([^"]*)"`).exec(s)?.[1] ?? '')
  const p = params(key), d = params(keyData), spin = Number(/\bspinCount\s*=\s*"(\d+)"/.exec(key)?.[1])
  if (!(spin >= 0 && spin <= 10_000_000)) throw unsupported()
  const base = await spinHash(p.hash.spin, p.salt, utf16(password), spin, true)
  const wrapped = (block: Uint8Array, value: Buffer) => {
    if (value.length % 16) throw damaged()
    return cbc(false, fit(digest(p.hash.name, base, block), p.keyBytes), fit(p.salt, 16), value)
  }
  const input = wrapped(BLOCK.verifier, attr(key, 'encryptedVerifierHashInput')), expected = wrapped(BLOCK.verifierHash, attr(key, 'encryptedVerifierHashValue'))
  const actual = digest(p.hash.name, input.subarray(0, p.salt.length))
  if (expected.length < actual.length || !timingSafeEqual(actual, expected.subarray(0, actual.length))) throw new DecryptError('password', WRONG)
  const secret = wrapped(BLOCK.key, attr(key, 'encryptedKeyValue')).subarray(0, d.keyBytes)
  if (secret.length !== d.keyBytes) throw damaged()

  if (integrity) {
    const iv = (block: Uint8Array) => fit(digest(d.hash.name, d.salt, block), 16)
    const take = (name: string, block: Uint8Array) => { const value = attr(integrity, name); if (value.length % 16) throw damaged(); return cbc(false, secret, iv(block), value).subarray(0, d.hash.size) }
    const mac = createHmac(d.hash.name, take('encryptedHmacKey', BLOCK.hmacKey))
    for (let at = 0; at < data.length; at += 8 << 20) { mac.update(data.subarray(at, at + (8 << 20))); await breathe() }
    const stored = take('encryptedHmacValue', BLOCK.hmacValue), found = mac.digest()
    if (stored.length !== found.length || !timingSafeEqual(stored, found)) throw new DecryptError('damaged', 'The file has been changed or damaged since it was encrypted, and cannot be opened.')
  }
  const out = new Uint8Array(size)
  for (let i = 0, at = 0; at < size; i++, at += SEGMENT) {
    const from = 8 + at, part = data.subarray(from, Math.min(from + SEGMENT, data.length)), whole = part.length - (part.length % 16)
    if (whole < Math.min(SEGMENT, size - at)) throw damaged()
    const plain = cbc(false, secret, fit(digest(d.hash.name, d.salt, le32(i)), 16), part.subarray(0, whole))
    out.set(plain.subarray(0, Math.min(SEGMENT, size - at)), at)
    if (i % 512 === 511) await breathe()
  }
  return out
}

/** Office 2007's encryption: AES in ECB mode with a SHA-1 key. */
async function standard(info: Uint8Array, data: Uint8Array, size: number, password: string): Promise<Uint8Array> {
  const v = new DataView(info.buffer, info.byteOffset, info.byteLength), header = v.getUint32(8, true)
  if (header < 32 || 12 + header + 40 > info.length) throw damaged()
  const algorithm = v.getUint32(12 + 8, true), bits = v.getUint32(12 + 16, true) || 128
  if (![0x660e, 0x660f, 0x6610].includes(algorithm) || ![128, 192, 256].includes(bits)) throw unsupported()
  const at = 12 + header, saltSize = v.getUint32(at, true)
  if (saltSize !== 16 || at + 40 + 32 > info.length) throw damaged()
  const salt = info.subarray(at + 4, at + 20), verifier = info.subarray(at + 20, at + 36), hash = info.subarray(at + 40, at + 72)
  const spun = await spinHash('SHA-1', salt, utf16(password), 50_000, true), final = digest('sha1', spun, le32(0))
  const derive = (fill: number) => { const b = Buffer.alloc(64, fill); for (let i = 0; i < 20; i++) b[i] ^= final[i]; return digest('sha1', b) }
  const key = Buffer.concat([derive(0x36), derive(0x5c)]).subarray(0, bits / 8)
  const ecb = (part: Uint8Array) => { const c = createDecipheriv(`aes-${bits}-ecb`, key, null); c.setAutoPadding(false); return Buffer.concat([c.update(part), c.final()]) }
  if (!timingSafeEqual(digest('sha1', ecb(verifier)), ecb(hash).subarray(0, 20))) throw new DecryptError('password', WRONG)
  const body = data.subarray(8), out = new Uint8Array(size), whole = body.length - (body.length % 16)
  if (whole < size) throw damaged()
  for (let from = 0; from < size; from += 1 << 20) {
    const plain = ecb(body.subarray(from, Math.min(from + (1 << 20), whole)))
    out.set(plain.subarray(0, Math.min(plain.length, size - from)), from)
    await breathe()
  }
  return out
}

// ----- writing ---------------------------------------------------------------------------------------

const SPIN = 100_000

/**
 * Encrypt a package given as chunks. Only ciphertext is kept while it is put together, and nothing
 * leaves before all of it is there (the file starts with the size, and ends up with the HMAC in front).
 */
export async function* encryptPackage(chunks: AsyncIterable<Uint8Array> | Iterable<Uint8Array>, password: string): AsyncGenerator<Uint8Array> {
  const secret = randomBytes(32), dataSalt = randomBytes(16), out: Uint8Array[] = [], sizeField = Buffer.alloc(8)
  out.push(sizeField)
  let size = 0, segment = 0, filled = 0
  const buffer = Buffer.alloc(SEGMENT)
  const flush = () => {
    out.push(cbc(true, secret, digest('sha512', dataSalt, le32(segment++)).subarray(0, 16), pad(buffer.subarray(0, filled))))
    filled = 0
  }
  for await (const chunk of chunks) {
    size += chunk.length
    for (let at = 0; at < chunk.length;) {
      const n = Math.min(SEGMENT - filled, chunk.length - at)
      buffer.set(chunk.subarray(at, at + n), filled)
      filled += n
      at += n
      if (filled === SEGMENT) { flush(); if (segment % 512 === 0) await breathe() }
    }
  }
  if (filled) flush()
  buffer.fill(0)
  sizeField.writeBigUInt64LE(BigInt(size))
  const hmacKey = randomBytes(64), mac = createHmac('sha512', hmacKey)
  for (const part of out) mac.update(part)
  const iv = (block: Uint8Array) => digest('sha512', dataSalt, block).subarray(0, 16)
  const salt = randomBytes(16), base = await spinHash('SHA-512', salt, utf16(password), SPIN, true), verifier = randomBytes(16)
  const wrap = (block: Uint8Array, value: Uint8Array) => cbc(true, digest('sha512', base, block).subarray(0, 32), salt, pad(value)).toString('base64')
  const common = 'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"'
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">' +
    `<keyData ${common} saltValue="${dataSalt.toString('base64')}"/>` +
    `<dataIntegrity encryptedHmacKey="${cbc(true, secret, iv(BLOCK.hmacKey), hmacKey).toString('base64')}" encryptedHmacValue="${cbc(true, secret, iv(BLOCK.hmacValue), mac.digest()).toString('base64')}"/>` +
    '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<p:encryptedKey spinCount="${SPIN}" ${common} saltValue="${salt.toString('base64')}" encryptedVerifierHashInput="${wrap(BLOCK.verifier, verifier)}" encryptedVerifierHashValue="${wrap(BLOCK.verifierHash, digest('sha512', verifier))}" encryptedKeyValue="${wrap(BLOCK.key, secret)}"/>` +
    '</keyEncryptor></keyEncryptors></encryption>'
  yield* buildCfb([...dataSpaces(), { path: 'EncryptionInfo', data: Buffer.concat([Buffer.from([4, 0, 4, 0, 0x40, 0, 0, 0]), Buffer.from(xml, 'utf8')]) }, { path: 'EncryptedPackage', data: out }])
}

/** The fixed streams that tell a reader what kind of protection the file has (MS-OFFCRYPTO 2.2). */
function dataSpaces(): { path: string; data: Uint8Array }[] {
  const text = (s: string) => { const b = Buffer.from(s, 'utf16le'); return Buffer.concat([le32(b.length), b, Buffer.alloc((4 - (b.length % 4)) % 4)]) }
  const versions = Buffer.concat([le32(1), le32(1), le32(1)]), entry = Buffer.concat([le32(1), le32(0), text('EncryptedPackage'), text('StrongEncryptionDataSpace')])
  const id = Buffer.concat([le32(1), text('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}')]), dir = '\u0006DataSpaces/'
  return [
    { path: dir + 'Version', data: Buffer.concat([text('Microsoft.Container.DataSpaces'), versions]) },
    { path: dir + 'DataSpaceMap', data: Buffer.concat([le32(8), le32(1), le32(entry.length + 4), entry]) },
    { path: dir + 'DataSpaceInfo/StrongEncryptionDataSpace', data: Buffer.concat([le32(8), le32(1), text('StrongEncryptionTransform')]) },
    { path: dir + 'TransformInfo/StrongEncryptionTransform/\u0006Primary', data: Buffer.concat([le32(id.length + 4), id, text('Microsoft.Container.EncryptionTransform'), versions, le32(0), le32(0), le32(0), le32(4)]) }
  ]
}
