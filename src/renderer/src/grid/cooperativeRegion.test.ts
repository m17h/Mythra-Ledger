import { afterEach, describe, expect, it, vi } from 'vitest'
import { MAX_COLS, parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { currentRegion, currentRegionAsync } from './selection'
import { selectAll } from '../commands/nav'
import { docHostEnabled } from '../host/flag'
import { useDoc } from '../state/doc'

const original = useDoc.getState().workbook
afterEach(() => { useDoc.getState().setWorkbook(original); vi.unstubAllGlobals(); vi.restoreAllMocks() })

describe('cooperative current region', () => {
  it('matches the synchronous search and yields inside long boundary scans', async () => {
    const sheet = new Workbook().sheets[0]
    for (let row = 0; row < 2000; row++) for (let col = 0; col < 3; col++) sheet.cells.set(row * MAX_COLS + col, { value: 1 })
    const yielding = vi.fn(() => Promise.resolve())
    vi.stubGlobal('scheduler', { yield: yielding })
    let now = 0
    vi.spyOn(performance, 'now').mockImplementation(() => now += 0.1)
    const at = { row: 500, col: 1 }
    expect(await currentRegionAsync(sheet, at, () => false)).toEqual(currentRegion(sheet, at))
    expect(yielding.mock.calls.length).toBeGreaterThan(1)
    expect(await currentRegionAsync(sheet, at, () => true)).toBeNull()
  })

  // The DocumentHost computes the region in the worker (no local cooperative scan to interleave).
  it.skipIf(docHostEnabled())('does not install an asynchronous selection over a newer selection/document', async () => {
    const wb = new Workbook(), sheet = wb.sheets[0]
    for (let row = 0; row < 10000; row++) sheet.cells.set(row * MAX_COLS, { value: row })
    useDoc.getState().setWorkbook(wb)
    const pending: (() => void)[] = []
    vi.stubGlobal('scheduler', { yield: () => new Promise<void>(resolve => pending.push(resolve)) })
    selectAll()
    const selection = { active: { row: 20, col: 0 }, ranges: [parseRange('A21')!] }
    useDoc.getState().setSelection(selection)
    pending.shift()!()
    await Promise.resolve(); await Promise.resolve(); await Promise.resolve()
    expect(useDoc.getState().selection).toBe(selection)
    useDoc.getState().setWorkbook(new Workbook())
    expect(useDoc.getState().selection.ranges).toEqual([parseRange('A1')!])
  })
})

