// Save snapshots are revision-consistent even when the document changes while blocks are still
// being encoded: structural shifts (row orders), bulk sort writes and engine value writes bypass
// the mirror's copy-on-write, so the first mutation freezes the unencoded blocks (Workbook
// onBeforeMutation). Each test mutates between encode slices and checks the saved file is exactly
// the snapshot.
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '../../../core/model/workbook'
import { createEngine } from '../../../core/engine'
import { importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { insertRows, setCellInput, sortRange } from '../../../core/commands'
import { HostState, runHostSave } from './hostCore'
import { validRendererSave } from './protocol'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-iso-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

const ROWS = 20_000 // five 4096-row blocks

function numbered(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < ROWS; r++) {
      wb.setCell(s.id, r, 0, { value: r })
      wb.setCell(s.id, r, 1, { value: ROWS - r })
    }
  })
  return wb
}

/** Save with a yield after every encoded block; `during` runs at the given yield. */
async function saveDuring(wb: Workbook, during: () => void, at = 1): Promise<Workbook> {
  const path = join(dir, `Book${Math.random().toString(36).slice(2)}.xlsx`)
  let yields = 0, ran = false
  const job = beginHostSave(wb, new SaveMirror(wb), {
    budgetMs: 0,
    yieldFn: async () => { if (++yields === at) { during(); ran = true } await new Promise(r => setTimeout(r, 0)) }
  })
  const req = validRendererSave(await job.request())
  expect(ran).toBe(true) // the mutation really landed between encode slices
  await runHostSave({ ...req, path }, new HostState())
  job.commit()
  return importXlsx(new Uint8Array(await readFile(path)))
}

describe('save snapshot isolation', { timeout: 120_000 }, () => {
  it('a row inserted while later blocks are encoding does not shift them', async () => {
    const wb = numbered()
    const s = wb.sheets[0]
    const back = (await saveDuring(wb, () => insertRows(wb, s.id, 0, 1))).sheets[0]
    for (const r of [0, 4095, 4096, 8191, 8192, 12287, 16384, ROWS - 1]) expect(back.getValue(r, 0)).toBe(r)
    expect(back.getValue(ROWS, 0)).toBeNull()
    expect(s.getValue(0, 0)).toBeNull() // the live document did shift
    expect(s.getValue(1, 0)).toBe(0)
  })

  it('a sort while encoding does not leak into the saved file', async () => {
    const wb = numbered()
    const s = wb.sheets[0]
    const range = { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 1 } }
    const back = (await saveDuring(wb, () => sortRange(wb, s.id, range, [{ col: 0, descending: true }]))).sheets[0]
    for (const r of [0, 1, 5000, 9000, 13000, ROWS - 1]) {
      expect(back.getValue(r, 0)).toBe(r)
      expect(back.getValue(r, 1)).toBe(ROWS - r)
    }
    expect(s.getValue(0, 0)).toBe(ROWS - 1)
  })

  it('a recalculated dependent formula keeps its snapshot value', async () => {
    const wb = numbered()
    const s = wb.sheets[0]
    wb.transact('f', () => {
      setCellInput(wb, s.id, 0, 3, '1')
      setCellInput(wb, s.id, ROWS - 1, 3, '=D1*1')
    })
    expect(s.getValue(ROWS - 1, 3)).toBe(1)
    const back = (await saveDuring(wb, () => setCellInput(wb, s.id, 0, 3, '101'))).sheets[0]
    expect(back.getValue(0, 3)).toBe(1)
    expect(back.getValue(ROWS - 1, 3)).toBe(1)
    expect(back.getCell(ROWS - 1, 3)?.formula).toBe('D1*1')
    expect(s.getValue(ROWS - 1, 3)).toBe(101)
  })

  it('an undo while encoding is isolated too', async () => {
    const wb = numbered()
    const s = wb.sheets[0]
    insertRows(wb, s.id, 10, 2)
    const back = (await saveDuring(wb, () => wb.undo())).sheets[0]
    expect(back.getValue(9, 0)).toBe(9)
    expect(back.getValue(10, 0)).toBeNull()
    expect(back.getValue(12, 0)).toBe(10)
    expect(back.getValue(ROWS + 1, 0)).toBe(ROWS - 1)
  })
})
