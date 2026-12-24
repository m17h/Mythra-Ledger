/** Old .xls encryption: Excel's own file, and one made here for the older kind (which Excel no longer writes). */
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { buildCfb, Cfb } from '../../core/io/cfb'
import { fileKind } from '../../core/io/foreign/detect'
import { xlsToPackage } from '../../core/io/foreign/xls'
import { importXlsx } from '../../core/io/xlsx'
import { DecryptError } from './office'
import { decryptXls, isEncryptedXls } from './xls'

const file = (name: string) => new Uint8Array(readFileSync(new URL(`../../core/io/foreign/fixtures/${name}`, import.meta.url)))
const first = async (bytes: Uint8Array) => (await importXlsx(await (await xlsToPackage(bytes)).package())).sheets[0].getValue(0, 0)
const reason = (bytes: Uint8Array, password: string) => { try { decryptXls(bytes, password); return 'opened' } catch (e) { return e instanceof DecryptError ? e.reason : String(e) } }

function rc4(key: Uint8Array, data: Uint8Array): Uint8Array {
  const s = Array.from({ length: 256 }, (_, i) => i)
  for (let i = 0, j = 0; i < 256; i++) { j = (j + s[i] + key[i % key.length]) % 256; const t = s[i]; s[i] = s[j]; s[j] = t }
  let i = 0, j = 0
  return data.map((x) => { i = (i + 1) % 256; j = (j + s[i]) % 256; const t = s[i]; s[i] = s[j]; s[j] = t; return x ^ s[(s[i] + s[j]) % 256] })
}
const md5 = (...p: Uint8Array[]) => { const h = createHash('md5'); for (const x of p) h.update(x); return h.digest() }

/** A plain .xls with the encryption of Excel 97; `info` in place of the record that says how. */
function encrypt97(plain: Uint8Array, password: string, info?: Uint8Array): Uint8Array {
  const book = Buffer.from(new Cfb(plain).stream('Workbook')!), salt = Buffer.from('0123456789abcdef'), verifier = Buffer.from('fedcba9876543210')
  const short = md5(Buffer.from(password, 'utf16le')).subarray(0, 5), mixed = md5(...Array.from({ length: 16 }, () => [short, salt]).flat()).subarray(0, 5)
  const key = (n: number) => { const b = Buffer.alloc(4); b.writeUInt32LE(n); return md5(mixed, b) }
  const pass = info ?? Buffer.concat([Buffer.from([1, 0, 1, 0, 1, 0]), salt, rc4(key(0), Buffer.concat([verifier, md5(verifier)]))])
  // In place of the name of the last user, whose record has room for it.
  let at = 0
  while (book.readUInt16LE(at) !== 0x5c) at += 4 + book.readUInt16LE(at + 2)
  const room = book.readUInt16LE(at + 2)
  book.writeUInt16LE(0x2f, at); book.writeUInt16LE(pass.length, at + 2); Buffer.from(pass).copy(book, at + 4)
  book.writeUInt16LE(0x5c, at + 4 + pass.length); book.writeUInt16LE(room - pass.length - 4, at + 6 + pass.length)
  const out = Buffer.concat(Array.from({ length: Math.ceil(book.length / 1024) }, (_, n) => Buffer.from(rc4(key(n), book.subarray(n * 1024, n * 1024 + 1024)))))
  for (let p = 0; p + 4 <= book.length;) {
    const id = book.readUInt16LE(p), size = book.readUInt16LE(p + 2)
    book.copy(out, p, p, p + ([0x809, 0x2f, 0xe1].includes(id) ? 4 + size : id === 0x85 ? 8 : 4))
    p += 4 + size
  }
  return new Uint8Array(Buffer.concat(buildCfb([{ path: 'Workbook', data: out }])))
}

describe('encrypted .xls files', () => {
  it('Excel 2003: opens with the password only', async () => {
    const f = file('rc4-capi.xls')
    expect([isEncryptedXls(f), isEncryptedXls(file('book.xls')), fileKind(f), reason(f, 'wrong'), reason(f, '')]).toEqual([true, false, 'encrypted', 'password', 'password'])
    expect(await first(decryptXls(f, 'test-pass'))).toBe('secret')
    await expect(xlsToPackage(f)).rejects.toThrow('password')
  })
  it('protected workbooks open with the password every Excel knows', async () => {
    const wb = await importXlsx(await (await xlsToPackage(decryptXls(file('protected.xls'), 'VelvetSweatshop'))).package()), [a] = wb.sheets
    expect([a.props.protection?.password, a.props.protection?.allowSort, a.props.protectedRanges?.map((r) => [r.name, !!r.password]), !!wb.props.protection?.password]).toEqual([expect.anything(), true, [['Open', false], ['Secret', true]], true])
  })
  it('Excel 97', async () => {
    const plain = file('mac.xls'), f = encrypt97(plain, 'päss 97')
    expect([isEncryptedXls(f), reason(f, 'pass 97')]).toEqual([true, 'password'])
    expect(await first(decryptXls(f, 'päss 97'))).toBe(await first(plain))
  })
  it('says so when it is older still, or damaged', () => {
    const plain = file('mac.xls')
    expect(reason(encrypt97(plain, 'x', Buffer.from([0, 0, 0x12, 0x34, 0x56, 0x78])), 'x')).toBe('unsupported')
    expect(reason(encrypt97(plain, 'x', Buffer.from([1, 0, 1, 0, 1, 0, 9])), 'x')).toBe('damaged')
    expect(reason(file('rc4-capi.xls').slice(0, 3000), 'test-pass')).toMatch(/damaged|password/)
  })
})
