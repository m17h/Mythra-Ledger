import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { streamZip } from './streamZip'
import { BlockCache, DeflateScheduler } from './zipWriter'
import { readCentralDirectory, inflateText } from '../../core/io/fast/zipReader'

const bytes = (text: string) => new TextEncoder().encode(text)
async function collect(source: AsyncIterable<Uint8Array>) { const chunks: Uint8Array[] = []; for await (const chunk of source) chunks.push(chunk); return new Uint8Array(Buffer.concat(chunks)) }
it('streams ZIP descriptors, Unicode names, stored media and keyed blocks with verified CRCs', async () => {
  const cache = new BlockCache()
  for (const reuse of [false, true]) {
    async function* chunks() {
      yield { key: 'a', data: reuse ? new Uint8Array() : bytes('hello '.repeat(10000)) }
      yield { key: 'b', data: reuse ? new Uint8Array() : bytes('😀'.repeat(10000)) }
    }
    const file = await collect(streamZip([{ name: 'café.xml', data: chunks() }, { name: 'media.bin', data: new Uint8Array([0, 1, 255]), store: true }, { name: 'empty.xml', data: new Uint8Array() }], { cache, concurrency: 3 }))
    const zip = await JSZip.loadAsync(file, { checkCRC32: true })
    expect(await zip.file('café.xml')!.async('string')).toBe('hello '.repeat(10000) + '😀'.repeat(10000))
    expect([...await zip.file('media.bin')!.async('uint8array')]).toEqual([0, 1, 255])
    expect(await zip.file('empty.xml')!.async('string')).toBe('')
    expect(await inflateText(file, readCentralDirectory(file).get('café.xml'))).toBe('hello '.repeat(10000) + '😀'.repeat(10000))
  }
  expect(cache.hits).toBeGreaterThanOrEqual(2)
})
it('does not pull the entire source before the consumer accepts the ZIP header', async () => {
  let pulled = 0
  async function* source() { for (let i = 0; i < 1000; i++) { pulled++; yield { data: bytes('x'.repeat(1024)) } } }
  const zip = streamZip([{ name: 'sheet.xml', data: source() }], { concurrency: 2 })
  await zip.next()
  expect(pulled).toBe(0)
  await zip.next(); await zip.next()
  expect(pulled).toBeLessThanOrEqual(2)
  await zip.return(undefined)
})
it('bounds compression jobs globally and releases permits even on failure', async () => {
  const scheduler = new DeflateScheduler(4)
  let active = 0, peak = 0
  const jobs = Array.from({ length: 40 }, (_, i) => scheduler.run(async () => {
    active++; peak = Math.max(peak, active)
    try { await new Promise(resolve => setTimeout(resolve, 1)); if (i === 5) throw new Error('injected') }
    finally { active-- }
  }))
  const result = await Promise.allSettled(jobs)
  expect(peak).toBe(4)
  expect(active).toBe(0)
  expect(result.filter(r => r.status === 'rejected')).toHaveLength(1)
})
