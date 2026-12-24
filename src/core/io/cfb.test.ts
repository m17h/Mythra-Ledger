import { describe, expect, it } from 'vitest'
import { buildCfb, Cfb, isCfb } from './cfb'

const bytes = (n: number, seed = 1) => Uint8Array.from({ length: n }, (_, i) => (i * 31 + seed * 7 + (i >> 8)) & 255)
const file = (streams: Parameters<typeof buildCfb>[0]) => new Uint8Array(Buffer.concat(buildCfb(streams)))

describe('compound files', () => {
  it('gives back what was written: empty, small, big and nested streams', () => {
    const sizes = [0, 1, 63, 64, 65, 4095, 4096, 4097, 70_000]
    const streams = sizes.map((n, i) => ({ path: i % 3 ? `S${n}` : `Dir ${i}/Sub/S${n}`, data: bytes(n, i) }))
    const f = file(streams), c = new Cfb(f)
    expect(isCfb(f) && f.length % 512).toBe(0)
    expect(c.names().sort()).toEqual(streams.map((s) => s.path.toLowerCase()).sort())
    for (const s of streams) expect(Buffer.compare(c.stream(s.path)!, s.data), s.path).toBe(0)
    expect(c.stream('nope')).toBeUndefined()
  })

  it('needs a second table of sectors above 7 MB', () => {
    const data = bytes(9_000_000), c = new Cfb(file([{ path: 'Big', data: [data.subarray(0, 5), data.subarray(5)] }, { path: 'x', data: bytes(10) }]))
    expect(Buffer.compare(c.stream('big')!, data)).toBe(0)
    expect(c.stream('x')).toHaveLength(10)
  })

  it('survives damage without hanging', () => {
    const good = file([{ path: 'A', data: bytes(20_000) }, { path: 'B/C', data: bytes(100) }])
    const read = (f: Uint8Array) => { try { const c = new Cfb(f); for (const n of c.names()) expect(c.stream(n)!.length).toBeLessThanOrEqual(f.length) } catch (e) { expect(e).toBeInstanceOf(Error) } }
    for (let n = 0; n < good.length; n += 97) read(good.subarray(0, n))
    let x = 12345
    for (let i = 0; i < 3000; i++) {
      const f = good.slice()
      for (let k = 0; k < 6; k++) { x = (x * 1103515245 + 12345) & 0x7fffffff; f[k < 3 ? x % 2048 : x % f.length] = x >> 8 }
      read(f)
    }
    // A chain that points at itself.
    const loop = good.slice(), v = new DataView(loop.buffer), fat = (v.getUint32(76, true) + 1) * 512
    for (let i = 1; i < 60; i++) v.setUint32(fat + i * 4, i, true)
    read(loop)
  })
})
