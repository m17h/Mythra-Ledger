import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { readCentralDirectory, inflateEntry, inflateChunks, ZIP_READ_LIMITS } from './zipReader'
import { crc32 } from './crc32'
import { importXlsxFast } from '../fastImport'
import { importXlsx, exportXlsx } from '../xlsx'
import { Workbook } from '../../model/workbook'

async function fixture(compression: 'STORE' | 'DEFLATE') {
  const zip = new JSZip()
  zip.file('hello.xml', 'hello 😀'.repeat(1000))
  return zip.generateAsync({ type: 'uint8array', compression })
}
it('computes ZIP CRC incrementally', () => {
  const a = new TextEncoder().encode('1234'), b = new TextEncoder().encode('56789')
  expect(crc32(new TextEncoder().encode('123456789'))).toBe(0xcbf43926)
  expect(crc32(b, crc32(a))).toBe(0xcbf43926)
})
for (const compression of ['STORE', 'DEFLATE'] as const) it(`validates ${compression} CRC and size, including whole-entry reads`, async () => {
  const bytes = await fixture(compression), e = readCentralDirectory(bytes).get('hello.xml')!
  expect((await inflateEntry(bytes, e)).length).toBe(e.size)
  await expect(inflateEntry(bytes, { ...e, crc: e.crc ^ 1 })).rejects.toThrow(/CRC/)
  await expect(inflateEntry(bytes, { ...e, size: e.size - 1 })).rejects.toThrow(/size/)
  await expect(inflateEntry(bytes, { ...e, size: e.size + 1 })).rejects.toThrow(/size/)
})
it('rejects forged directory sizes, excess counts and cumulative resource limits', async () => {
  const bytes = await fixture('STORE')
  expect(() => readCentralDirectory(bytes, { ...ZIP_READ_LIMITS, maxEntries: 0 })).toThrow(/resource limit/)
  expect(() => readCentralDirectory(bytes, { ...ZIP_READ_LIMITS, maxEntryBytes: 10 })).toThrow(/resource limit/)
  expect(() => readCentralDirectory(bytes, { ...ZIP_READ_LIMITS, maxTotalBytes: 10 })).toThrow(/resource limit/)
  const bad = bytes.slice(), end = bad.length - 22
  new DataView(bad.buffer).setUint32(end + 16, 0xfffffff0, true)
  expect(() => readCentralDirectory(bad)).toThrow(/central directory/)
})
it('releases deflate backpressure when a consumer stops early', async () => {
  const bytes = await fixture('DEFLATE'), entry = readCentralDirectory(bytes).get('hello.xml')!
  for await (const _ of inflateChunks(bytes, entry)) break
})
it('refuses a stored workbook changed without updating its CRC in both importers', async () => {
  const wb = new Workbook(); wb.setCell(wb.sheets[0].id, 0, 0, { value: 123 })
  const zip = await JSZip.loadAsync(await exportXlsx(wb))
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' })
  const at = Buffer.from(bytes).indexOf('<v>123</v>')
  expect(at).toBeGreaterThan(0)
  bytes[at + 3] = 57
  await expect(importXlsxFast(bytes)).rejects.toThrow(/CRC/)
  await expect(importXlsx(bytes)).rejects.toThrow(/CRC/)
})
