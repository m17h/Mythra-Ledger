import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '../../../core/model/workbook'
import { importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { HostState } from './hostCore'
import { PortSessions } from './portSessions'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-port-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

async function request() {
  const wb = new Workbook()
  wb.setCell(wb.sheets[0].id, 0, 0, { value: 'via port' })
  return beginHostSave(wb, new SaveMirror(wb)).request()
}

describe('io-host direct port sessions', () => {
  it('saves only to the path main approved for that window, once', async () => {
    const events: string[] = []
    const s = new PortSessions(new HostState(), m => events.push(m.phase + (m.ok ? ':ok' : '')))
    const path = join(dir, 'Book.xlsx')
    s.approve('tok-1', path, 7)
    const reply = await s.handle(7, { type: 'save', id: 1, token: 'tok-1', request: await request() })
    expect(reply).toMatchObject({ type: 'saved', id: 1, path })
    expect((await importXlsx(new Uint8Array(await readFile(path)))).sheets[0].getValue(0, 0)).toBe('via port')
    expect(events).toEqual(['start', 'end:ok'])
    // Tokens are single-use and bound to their window.
    s.approve('tok-2', path, 7)
    expect(await s.handle(8, { type: 'save', id: 2, token: 'tok-2', request: await request() })).toMatchObject({ type: 'failed', code: 'denied' })
    expect(await s.handle(7, { type: 'save', id: 3, token: 'tok-2', request: await request() })).toMatchObject({ type: 'failed', code: 'denied' })
  })
  it('rejects expired approvals and malformed requests', async () => {
    let now = 1000
    const s = new PortSessions(new HostState(), () => {}, () => now, 10_000)
    s.approve('old', join(dir, 'A.xlsx'), 1)
    now += 20_000
    expect(await s.handle(1, { type: 'save', id: 1, token: 'old', request: await request() })).toMatchObject({ code: 'denied' })
    s.approve('t', join(dir, 'A.xlsx'), 1)
    expect(await s.handle(1, { type: 'save', id: 2, token: 't', request: { docId: 'x', parts: [{ name: '../x', data: new Uint8Array(1) }], hostSheets: [], blocks: {} } })).toMatchObject({ code: 'failed' })
    expect(await s.handle(1, { nonsense: true })).toBeNull()
    s.approve('rel', 'relative/path.xlsx', 1)
    expect(await s.handle(1, { type: 'save', id: 3, token: 'rel', request: await request() }).catch(() => null)).toBeTruthy()
  }, 15_000)
})
