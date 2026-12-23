import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '../../../core/model/workbook'
import { createEngine } from '../../../core/engine'
import { exportXlsx, importXlsx } from '../../../core/io/xlsx'
import { exportLimits } from '../../../core/io/sheetWriter'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { workbookSnapshot } from '../../../core/io/fast/snapshot'
import { HostState, runHostSave } from './hostCore'
import { validRendererSave } from './protocol'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-host-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

function bigBook(rows = 10_000): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  wb.withoutHistory(() => {
    for (let r = 0; r < rows; r++) {
      wb.setCell(s.id, r, 0, { value: r })
      wb.setCell(s.id, r, 1, { value: `text ${r % 100}` })
      wb.setCell(s.id, r, 2, { value: null, formula: `A${r + 1}*2` })
      if (r % 7 === 0) wb.setCell(s.id, r, 3, { value: r % 2 === 0 })
    }
    const bold = wb.styles.intern({ font: { bold: true } })
    wb.setCellStyleId(s.id, 5, 0, bold)
    wb.setRowHeight(s.id, 9000, 40)
    wb.setComment(s.id, 3, 3, { text: 'note' })
    wb.setCell(s.id, 9500, 6, { value: null, formula: 'SEQUENCE(3)' })
  })
  wb.engine!.recalculate(true)
  return wb
}

async function hostSave(wb: Workbook, mirror: SaveMirror, state: HostState, path: string, during?: () => void) {
  let yields = 0
  const job = beginHostSave(wb, mirror, { yieldFn: async () => { if (yields++ === 0) during?.(); await new Promise(r => setTimeout(r, 0)) } })
  const req = validRendererSave(await job.request())
  const result = await runHostSave({ ...req, path }, state)
  job.commit()
  return result
}

// Several exceljs imports of 10k–20k rows per test: generous timeout so a loaded parallel run does not flake.
describe('io-host background save', { timeout: 180_000 }, () => {
  const prev = exportLimits.largeSheetCells
  beforeEach(() => { exportLimits.largeSheetCells = 1000 })
  afterEach(() => { exportLimits.largeSheetCells = prev })

  it('writes the same workbook as the classic exporter', async () => {
    const wb = bigBook()
    const path = join(dir, 'Book.xlsx')
    await hostSave(wb, new SaveMirror(wb), new HostState(), path)
    const viaHost = await importXlsx(new Uint8Array(await readFile(path)))
    const classic = await importXlsx(await exportXlsx(wb))
    expect(workbookSnapshot(viaHost)).toEqual(workbookSnapshot(classic))
    expect(viaHost.sheets[0].getCell(9500, 6)?.formula).toBe('SEQUENCE(3)')
  })

  it('saves the snapshot even when the user edits during encoding', async () => {
    const wb = bigBook()
    const s = wb.sheets[0]
    const path = join(dir, 'Book.xlsx')
    await hostSave(wb, new SaveMirror(wb), new HostState(), path, () => {
      wb.setCell(s.id, 8000, 0, { value: 'edited later' })
      wb.setCell(s.id, 100, 1, { value: undefined as never })
    })
    const back = (await importXlsx(new Uint8Array(await readFile(path)))).sheets[0]
    expect(back.getValue(8000, 0)).toBe(8000)
    expect(back.getValue(100, 1)).toBe('text 0')
    expect(s.getValue(8000, 0)).toBe('edited later')
  })

  it('reuses every block for an unchanged resave and one block for a small edit', async () => {
    const wb = bigBook(20_000)
    const s = wb.sheets[0]
    const mirror = new SaveMirror(wb), state = new HostState()
    const path = join(dir, 'Book.xlsx')
    const first = await hostSave(wb, mirror, state, path)
    expect(first.reusedBlocks).toBe(0)
    const again = await hostSave(wb, mirror, state, path)
    expect(again.reusedBlocks).toBe(again.blocks)
    wb.setCell(s.id, 15_000, 0, { value: 42 })
    const edited = await hostSave(wb, mirror, state, path)
    // A15001 and its dependent C15001 (engine-recalculated) live in the same block.
    expect(edited.blocks - edited.reusedBlocks).toBe(1)
    const back = (await importXlsx(new Uint8Array(await readFile(path)))).sheets[0]
    expect(back.getValue(15_000, 0)).toBe(42)
    expect(back.getValue(15_000, 2)).toBe(84)
  })

  it('re-encodes blocks whose formula values the engine changed in place', async () => {
    const wb = bigBook(20_000)
    const s = wb.sheets[0]
    wb.setCell(s.id, 0, 5, { value: null, formula: 'A15001+1' })
    const mirror = new SaveMirror(wb), state = new HostState()
    const path = join(dir, 'Book.xlsx')
    await hostSave(wb, mirror, state, path)
    wb.setCell(s.id, 15_000, 0, { value: 1000 })
    expect(s.getValue(0, 5)).toBe(1001)
    const edited = await hostSave(wb, mirror, state, path)
    expect(edited.blocks - edited.reusedBlocks).toBe(2)
    const back = (await importXlsx(new Uint8Array(await readFile(path)))).sheets[0]
    expect(back.getValue(0, 5)).toBe(1001)
  })

  it('rejects malformed requests', () => {
    expect(() => validRendererSave({ docId: 'x', parts: [{ name: '../evil', data: new Uint8Array(1) }], hostSheets: [], blocks: {} })).toThrow()
    expect(() => validRendererSave({ docId: 'x', parts: [{ name: 'a.xml', data: new Uint8Array(1), hostSheet: 's' }], hostSheets: [], blocks: {} })).toThrow()
    const sheet = (rich: unknown) => ({ docId: 'x', parts: [{ name: 'a.xml', data: new Uint8Array(1), hostSheet: 's' }], hostSheets: [{ sheetId: 's', path: 'a.xml', head: '', tail: '', xf: [], nativeRows: [], dynamic: [], dynamicRanges: {}, rich }], blocks: { s: [] } })
    expect(() => validRendererSave(sheet({ styles: [[1, 'print', [[0, ''], [4, '<rPr><b/></rPr>']], '']] }))).not.toThrow()
    for (const bad of [null, {}, { styles: 'x' }, { styles: [[-1, 'print', [], '']] }, { styles: [[1, 'print', [[0]], '']] }, { styles: [[1, 2, [], '']] }]) expect(() => validRendererSave(sheet(bad))).toThrow('rich')
  })
})
