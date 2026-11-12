import { describe, expect, it, vi } from 'vitest'
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { toFileFormula } from '../../../core/engine/fileformat'
import { encodeBlock } from '../../../core/io/save/blocks'
import { inlineRenderer, type RenderJob } from '../../../core/io/save/assemble'
import { MAX_COLS } from '../../../core/model/address'
import { XmlPool } from './xmlPool'
import type { Cell } from '../../../core/model/types'

const built = join(process.cwd(), 'out', 'main', 'ioXmlWorker.js')

function jobs(): RenderJob[] {
  const out: RenderJob[] = []
  for (let b = 0; b < 6; b++) {
    const keys: number[] = [], cells: Cell[] = []
    for (let r = b * 4096; r < b * 4096 + 2000; r++) for (let c = 0; c < 3; c++) { keys.push(r * MAX_COLS + c); cells.push(c === 2 ? { value: r, formula: `XLOOKUP(A${r + 1},B:B,C:C)` } : { value: c ? `t${r}` : r }) }
    out.push({ key: `k${b}`, block: encodeBlock(`k${b}`, b, keys, cells, () => 0), native: [], xf: [], dynamic: [], dynamicRanges: {} })
  }
  return out
}

describe('XmlPool', () => {
  it('falls back to inline rendering when the worker script is missing', async () => {
    const warning = vi.spyOn(console, 'warn').mockImplementation(() => {})
    const pool = new XmlPool(join(process.cwd(), 'does-not-exist.js'))
    try {
      const out = await pool.render(jobs())
      expect(out).toHaveLength(6)
      await pool.render(jobs())
      expect(warning).toHaveBeenCalledOnce()
      expect(warning.mock.calls[0][0]).toContain('rendering inline')
      expect(pool.diagnostics.xmlFallback).toContain('missing script')
    } finally { await pool.close(); warning.mockRestore() }
  })
  it.skipIf(!existsSync(built))('renders on worker threads exactly like inline (built worker)', async () => {
    const pool = new XmlPool(built, 3)
    const [viaPool, viaInline] = await Promise.all([pool.render(jobs()), inlineRenderer(toFileFormula)(jobs())])
    const dec = new TextDecoder()
    const byKey = (rs: typeof viaPool) => Object.fromEntries(rs.map(r => [r.key, [dec.decode(r.xml), r.bounds]]))
    expect(byKey(viaPool)).toEqual(byKey(viaInline))
    expect(pool.diagnostics.xmlWorkerJobs).toBe(6)
    await pool.close()
  })
})
