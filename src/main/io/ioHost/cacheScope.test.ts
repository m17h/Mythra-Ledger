import { expect, it } from 'vitest'
import { Workbook } from '../../../core/model/workbook'
import { exportLeanParts } from '../../../core/io/save/leanPackage'
import { encodeBlock } from '../../../core/io/save/blocks'
import { HostCache } from '../../../core/io/save/assemble'
import { BlockCache } from '../zipWriter'
import { HostState, buildHostZip } from './hostCore'

it('cannot reuse a known block key from another window or document', async () => {
  const wb = new Workbook(), parts = await exportLeanParts(wb, () => ({ dynamic: [], ranges: {}, hasDynamic: false }))
  const id = wb.sheets[0].id, state = new HostState()
  const block = encodeBlock('known-key', 0, [0], [{ value: 'SECRET' }], () => 0)
  const request = { ...parts, docId: 'victim', namespace: 'window:1', path: 'unused', blocks: { [id]: [block] } }
  await buildHostZip(request, state)
  const ref = { ...request, blocks: { [id]: [{ ref: 'known-key', block: 0 }] } }
  await expect(buildHostZip({ ...ref, docId: 'other' }, state)).rejects.toThrow(/missing/)
  await expect(buildHostZip({ ...ref, namespace: 'window:2' }, state)).rejects.toThrow(/missing/)
  expect((await buildHostZip(ref, state)).reused).toBe(1)
})
it('bounds block, bounds, and compressed-alias metadata even for tiny identical blocks', () => {
  const cache = new HostCache(1024 * 1024, 3), zip = new BlockCache(1024 * 1024, 3)
  for (let i = 0; i < 10; i++) {
    const key = `doc:${i}`
    cache.putBlock(encodeBlock(key, 0, [], [], () => 0))
    cache.putBounds(key, { minR: 0, maxR: 0, minC: 0, maxC: 0, hasDynamic: false })
    zip.put('identical', { deflated: new Uint8Array([0]), crc: 0, size: 0 }, key)
  }
  expect(cache.blocks.size).toBe(3)
  expect(cache.bounds.size).toBe(3)
  expect(zip.peekKey('doc:0')).toBeUndefined()
  expect(zip.peekKey('doc:9')).toEqual({ size: 0 })
  cache.drop('doc'); zip.dropPrefix('doc:')
  expect(cache.blocks.size + cache.bounds.size).toBe(0)
  expect(zip.peekKey('doc:9')).toBeUndefined()
})
