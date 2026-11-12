import { describe, expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { backgroundSave } from './backgroundSave'

function book(): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.transact('fill', () => { for (let r = 0; r < 50; r++) wb.setCell(s.id, r, 0, { value: r }) })
  return wb
}

describe('backgroundSave', () => {
  it('marks the snapshot revision, not the current one', async () => {
    const wb = book()
    const before = wb.historyToken
    const bridge = { saveHost: vi.fn(async () => { wb.setCell(wb.sheets[0].id, 0, 1, { value: 'late edit' }); return { path: '/x/Book.xlsx', result: { bytes: 1, ms: 1, blocks: 0, reusedBlocks: 0 } } }) }
    const out = await backgroundSave(wb, '/x/Book.xlsx', bridge)
    expect(out).toMatchObject({ kind: 'saved', path: '/x/Book.xlsx', token: before })
    expect(wb.historyToken).not.toBe(before)
  })
  it('resends everything once when the host lost its cache, then falls back', async () => {
    const wb = book()
    const missing = { path: null, error: { code: 'missing' as const, message: 'lost' } }
    const bridge = { saveHost: vi.fn().mockResolvedValueOnce(missing).mockResolvedValueOnce({ path: '/x/B.xlsx' }) }
    expect((await backgroundSave(wb, '/x/B.xlsx', bridge)).kind).toBe('saved')
    expect(bridge.saveHost).toHaveBeenCalledTimes(2)
    const down = { saveHost: vi.fn().mockResolvedValue({ path: null, error: { code: 'crashed', message: 'gone' } }) }
    expect(await backgroundSave(wb, '/x/B.xlsx', down)).toEqual({ kind: 'fallback', reason: 'gone' })
    const denied = { saveHost: vi.fn().mockResolvedValue({ path: null, error: { code: 'failed', message: 'Could not save: read-only' } }) }
    await expect(backgroundSave(wb, '/x/B.xlsx', denied)).rejects.toThrow('read-only')
  })
})
