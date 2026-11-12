import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { inflateRawSync } from 'node:zlib'
import { BlockCache, buildZip, crc32, crc32Combine, preflightZipMetadata } from './zipWriter'
import { Workbook } from '../../core/model/workbook'
import { exportXlsxParts, importXlsx } from '../../core/io/xlsx'
import { createEngine } from '../../core/engine'

const concat = (chunks: Uint8Array[]) => Buffer.concat(chunks.map(c => Buffer.from(c.buffer, c.byteOffset, c.length)))
const text = (n: number, seed = 1) => {
  let s = ''
  for (let i = 0; i < n; i++) s += `<row r="${i + 1}"><c r="A${i + 1}"><v>${(i * seed) % 977}</v></c></row>`
  return new TextEncoder().encode(s)
}

describe('zipWriter', () => {
  it('preflights entry and size limits without allocating or compressing huge input', async () => {
    expect(() => preflightZipMetadata([{ name: 'sheet.xml', size: 0xffffffff }])).toThrow(/ZIP64 is not supported/)
    expect(() => preflightZipMetadata([{ name: 'a', size: 0x80000000, stored: true }, { name: 'b', size: 0x80000000, stored: true }])).toThrow(/4 GB/)
    const data = new Uint8Array(0)
    await expect(buildZip(Array.from({ length: 65536 }, (_, i) => ({ name: `${i}`, data })))).rejects.toThrow(/65,534/)
  })
  it('combines CRCs exactly', () => {
    const a = text(1000), b = text(3000, 7)
    const whole = new Uint8Array(a.length + b.length)
    whole.set(a); whole.set(b, a.length)
    expect(crc32Combine(crc32(a), crc32(b), b.length)).toBe(crc32(whole))
    expect(crc32Combine(crc32(a), crc32(new Uint8Array(0)), 0)).toBe(crc32(a))
  })

  it('writes a valid zip whose chunked deflate parts inflate byte-exactly', async () => {
    const big = text(60_000)
    const parts = [
      { name: '[Content_Types].xml', data: new TextEncoder().encode('<Types/>') },
      { name: 'xl/worksheets/sheet1.xml', data: [big.subarray(0, 100_000), big.subarray(100_000)] },
      { name: 'xl/media/image1.png', data: new Uint8Array([1, 2, 3, 4]), store: true },
      { name: 'empty.xml', data: new Uint8Array(0) }
    ]
    const zip = await buildZip(parts, { blockSize: 64 * 1024 })
    const file = concat(zip.chunks)
    expect(file.length).toBe(zip.bytes)
    const read = await JSZip.loadAsync(file)
    expect(Buffer.from(await read.file('xl/worksheets/sheet1.xml')!.async('uint8array')).equals(Buffer.from(big))).toBe(true)
    expect([...await read.file('xl/media/image1.png')!.async('uint8array')]).toEqual([1, 2, 3, 4])
    expect(await read.file('[Content_Types].xml')!.async('string')).toBe('<Types/>')
    expect((await read.file('empty.xml')!.async('uint8array')).length).toBe(0)
  })

  it('reuses cached compressed blocks for unchanged content', async () => {
    const cache = new BlockCache()
    const a = text(50_000), b = text(50_000, 3)
    await buildZip([{ name: 's.xml', data: [a, b] }], { cache, blockSize: 1 << 20 })
    const misses = cache.misses
    const second = await buildZip([{ name: 's.xml', data: [a, b] }], { cache, blockSize: 1 << 20 })
    expect(cache.misses).toBe(misses)
    expect(cache.hits).toBeGreaterThanOrEqual(2)
    const out = await JSZip.loadAsync(concat(second.chunks))
    expect((await out.file('s.xml')!.async('uint8array')).length).toBe(a.length + b.length)
    // Keyed chunks skip even the hash.
    await buildZip([{ name: 's.xml', data: [a], chunkKeys: ['k1'] }], { cache })
    const hits = cache.hits
    const keyed = await buildZip([{ name: 's.xml', data: [a], chunkKeys: ['k1'] }], { cache })
    expect(cache.hits).toBe(hits + 1)
    expect(Buffer.from(inflateRawSync(concat(keyed.chunks).subarray(30 + 5))).subarray(0, 10).toString()).toBe('<row r="1"')
  })

  it('round-trips an exported workbook package', async () => {
    const wb = new Workbook()
    createEngine(wb)
    const id = wb.sheets[0].id
    wb.transact('fill', () => {
      for (let r = 0; r < 200; r++) {
        wb.setCell(id, r, 0, { value: r })
        wb.setCell(id, r, 1, { value: `text ${r}` })
        wb.setCell(id, r, 2, { value: null, formula: `A${r + 1}*2` })
      }
    })
    const parts = await exportXlsxParts(wb)
    const zip = await buildZip(parts)
    const back = await importXlsx(concat(zip.chunks))
    const s = back.sheets[0]
    expect(s.getValue(10, 0)).toBe(10)
    expect(s.getValue(10, 1)).toBe('text 10')
    expect(s.getCell(10, 2)?.formula).toBe('A11*2')
    expect(s.getValue(10, 2)).toBe(20)
  })
})
