import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '../../../core/model/workbook'
import type { FormulaProvider } from '../../../core/model/sheet'
import { createEngine } from '../../../core/engine'
import { importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import * as cmd from '../../../core/commands'
import { HostState, runHostSave } from './hostCore'
import { validRendererSave } from './protocol'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-ftext-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

async function hostSave(wb: Workbook, mirror: SaveMirror, state: HostState, path: string) {
  const job = beginHostSave(wb, mirror, { yieldFn: async () => {} })
  const req = validRendererSave(await job.request())
  const result = await runHostSave({ ...req, path }, state)
  job.commit()
  return result
}

/** Formula text of every formula cell, per sheet name, as saved (reopened) and as live. */
function formulas(wb: Workbook): Record<string, Record<number, string>> {
  const out: Record<string, Record<number, string>> = {}
  for (const s of wb.sheets) {
    const m: Record<number, string> = (out[s.name] = {})
    for (const [k, c] of s.cells) if (c.formula !== undefined) m[k] = c.formula
  }
  return out
}

// Formula text changes that are not cell writes (in-place reference rewrites, their undo, cross-sheet
// rewrites by an insert on another sheet, provider-only refreshes) must still invalidate the
// save block cache: a resave must never reuse a block with old formula text.
describe('resave after formula-text-only changes', { timeout: 120_000 }, () => {
  it('saves the current formula text through every path', async () => {
    const wb = new Workbook()
    createEngine(wb)
    const s1 = wb.sheets[0]
    const data = cmd.addSheet(wb, 'Data')
    for (let r = 0; r < 12_000; r += 500) cmd.setCellInput(wb, s1.id, r, 0, String(r))
    cmd.setCellInput(wb, data.id, 4, 0, '7')
    cmd.setCellInput(wb, s1.id, 9000, 2, '=Data!A5*2')
    cmd.setCellInput(wb, s1.id, 9001, 2, '=A9001+Data!A5')
    const mirror = new SaveMirror(wb), state = new HostState()
    const path = join(dir, 'Book.xlsx')
    const check = async () => {
      await hostSave(wb, mirror, state, path)
      const back = await importXlsx(new Uint8Array(await readFile(path)))
      expect(formulas(back)).toEqual(formulas(wb))
    }
    await check()
    cmd.insertRows(wb, data.id, 0, 3) // engine-owned rewrite of Sheet1's text
    await check()
    wb.undo()
    await check()
    wb.redo()
    await check()
    cmd.moveRange(wb, data.id, { start: { row: 7, col: 0 }, end: { row: 7, col: 0 } }, data.id, { row: 20, col: 1 }) // text path (adjustFormulasInPlace)
    await check()
    wb.undo()
    await check()
    cmd.renameSheet(wb, data.id, 'Input')
    await check()
    // A provider-only refresh: the engine's text changes with no write and no change set.
    const inner = (wb as unknown as { formulaProvider: FormulaProvider }).formulaProvider
    let epoch = 0
    wb.setFormulaProvider({
      revision: (sh) => inner.revision(sh) * 4 + epoch,
      text: (sh, k, raw, stamp) => {
        const t = inner.text(sh, k, raw, -1) ?? raw
        return epoch && t ? t.replace('*2', '*3') : t
      }
    })
    await check()
    epoch = 1
    await check()
    expect(s1.getCell(9000, 2)?.formula).toBe('Input!A8*3')
  })
})
