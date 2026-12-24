import { createCipheriv, createHash, randomBytes } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { importXlsx } from '../../core/io/xlsx'
import { buildCfb } from '../../core/io/cfb'
import { utf16 } from '../../core/crypto/passwords'
import { newJournalKey, openJournal, sealJournal } from './journal'
import { decryptPackage, DecryptError, encryptPackage, isEncryptedFile, WRONG } from './office'

/** Written by Excel 365 with the password "test-pass"; A1 holds "secret". */
const excel = new Uint8Array(readFileSync(join(import.meta.dirname, 'fixtures/excel-agile.xlsx')))
const seal = async (data: Uint8Array[], password: string) => { const out: Uint8Array[] = []; for await (const c of encryptPackage(data, password)) out.push(c); return new Uint8Array(Buffer.concat(out)) }
const reason = (f: Uint8Array, password: string) => decryptPackage(f, password).then(() => 'opened', (e) => (e instanceof DecryptError ? e.reason : String(e)))

describe('encrypted workbooks', { timeout: 60_000 }, () => {
  it('opens a file Excel encrypted, only with its password', async () => {
    expect(isEncryptedFile(excel)).toBe(true)
    const wb = await importXlsx(await decryptPackage(excel, 'test-pass'))
    expect(wb.sheets[0].getValue(0, 0)).toBe('secret')
    for (const wrong of ['', 'Test-pass', 'test-pass ']) expect(await reason(excel, wrong)).toBe('password')
    await expect(decryptPackage(excel, 'hunter2')).rejects.toThrow(WRONG)
  })

  it('writes what it can open again, whatever the size and the chunks', async () => {
    for (const n of [1, 15, 16, 4095, 4096, 4097, 200_001]) {
      const data = new Uint8Array(randomBytes(n)), f = await seal([data.subarray(0, n >> 1), new Uint8Array(0), data.subarray(n >> 1)], 'pässwörd 日本')
      expect(Buffer.compare(await decryptPackage(f, 'pässwörd 日本'), data), String(n)).toBe(0)
    }
    const a = await seal([new Uint8Array(100)], 'x'), b = await seal([new Uint8Array(100)], 'x')
    expect(Buffer.compare(a, b)).not.toBe(0)
    expect(Buffer.from(a).includes(Buffer.from(utf16('test')))).toBe(false)
  })

  it('notices a changed file, and gives up cleanly on a damaged one', async () => {
    const f = await seal([new Uint8Array(randomBytes(9000))], 'x')
    const changed = f.slice()
    changed[changed.length - 1500] ^= 4
    expect(await reason(changed, 'x')).toBe('damaged')
    for (const n of [600, 2000, 5000, f.length - 3000]) expect(await reason(f.slice(0, n), 'x')).toMatch(/damaged|password/)
    expect(await reason(new Uint8Array(4000), 'x')).toBe('damaged')
  })

  it('opens Office 2007 files (Standard encryption)', async () => {
    const data = new Uint8Array(randomBytes(5000)), salt = randomBytes(16), sha = (...p: Uint8Array[]) => createHash('sha1').update(Buffer.concat(p)).digest()
    const le = (n: number) => { const b = Buffer.alloc(4); b.writeUInt32LE(n); return b }
    let h = sha(salt, utf16('test-pass'))
    for (let i = 0; i < 50_000; i++) h = sha(le(i), h)
    h = sha(h, le(0))
    const x = Buffer.alloc(64, 0x36)
    for (let i = 0; i < 20; i++) x[i] ^= h[i]
    const key = sha(x).subarray(0, 16)
    const ecb = (b: Uint8Array) => { const c = createCipheriv('aes-128-ecb', key, null); c.setAutoPadding(false); return Buffer.concat([c.update(b), c.final()]) }
    const verifier = randomBytes(16), name = Buffer.from('Microsoft Enhanced RSA and AES Cryptographic Provider\0', 'utf16le')
    const header = Buffer.concat([le(0x24), le(0), le(0x660e), le(0x8004), le(128), le(0x18), le(0), le(0), name])
    const info = Buffer.concat([Buffer.from([4, 0, 2, 0]), le(0x24), le(header.length), header, le(16), salt, ecb(verifier), le(20), ecb(Buffer.concat([sha(verifier), Buffer.alloc(12)]))])
    const size = Buffer.alloc(8)
    size.writeUInt32LE(data.length)
    const f = new Uint8Array(Buffer.concat(buildCfb([{ path: 'EncryptionInfo', data: info }, { path: 'EncryptedPackage', data: Buffer.concat([size, ecb(Buffer.concat([data, Buffer.alloc(8)]))]) }])))
    expect(Buffer.compare(await decryptPackage(f, 'test-pass'), data)).toBe(0)
    expect(await reason(f, 'other')).toBe('password')
  })

  it('says so when it does not know the encryption', async () => {
    const f = new Uint8Array(Buffer.concat(buildCfb([{ path: 'EncryptionInfo', data: Buffer.from([4, 0, 3, 0, 16, 0, 0, 0, 0]) }, { path: 'EncryptedPackage', data: new Uint8Array(100) }])))
    expect(await reason(f, 'x')).toBe('unsupported')
  })
})

describe('encrypted AutoRecover journal', () => {
  it('needs the password, and drops a torn last batch', async () => {
    const k = await newJournalKey('test-pass'), a = sealJournal('{"v":"secret"}\n', k), b = sealJournal('second\n', k)
    expect(a + b).not.toContain('secret')
    expect(await openJournal(a + b, 'test-pass')).toBe('{"v":"secret"}\nsecond\n')
    expect(await openJournal(a + b.slice(0, 40), 'test-pass')).toBe('{"v":"secret"}\n')
    await expect(openJournal(a + b, 'nope')).rejects.toThrow(WRONG)
  })
})
