import { describe, expect, it } from 'vitest'
import { createEngine } from '../engine'
import { JournalStyles, journalRecords } from '../io/journal'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { parseRange } from '../model/address'
import { Workbook, type ChangeSet } from '../model/workbook'
import * as cmd from './index'
import type { QuickLook } from './quickAnalysis'

const R = (a: string) => parseRange(a)!
function book() {
  const wb = new Workbook(); createEngine(wb)
  const id = wb.sheets[0].id
  cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [['Name', 'Units'], ['A', '1'], ['B', '2'], ['C', '3']])
  cmd.setCellInput(wb, id, 9, 9, 'undone'); wb.undo()
  const seen: ChangeSet[] = []
  wb.on((cs) => seen.push(cs))
  return { wb, id, seen, state: () => JSON.stringify([[...wb.sheets[0].cells].map(([k, c]) => [k, c.value, c.formula]), wb.sheets[0].props, wb.names]) }
}
const LOOKS: QuickLook[] = [
  { show: 'format', kind: 'dataBar' }, { show: 'format', kind: 'greaterThan', value: '1' }, { show: 'totals', kind: 'sum', where: 'below' }, { show: 'totals', kind: 'percent', where: 'right' },
  { show: 'sparklines', type: 'line' }, { show: 'table' }
]

describe('a change shown for a look', () => {
  it('is there until it is taken back, and leaves no trace', () => {
    for (const look of LOOKS) {
      const { wb, id, seen, state } = book(), before = state(), token = wb.historyToken
      expect(cmd.quickLook(wb, id, R('A1:B4'), look)).toBe(true)
      expect(state(), look.show).not.toBe(before)
      expect([wb.historyToken === token, wb.undoLabel, wb.canRedo]).toEqual([true, 'Edit cells', true])
      cmd.endQuickLook(wb)
      expect(state(), look.show).toBe(before)
      expect([wb.historyToken === token, wb.canRedo]).toEqual([true, true])
      expect(seen).toHaveLength(2)
      expect(seen.every((cs) => cs.trial && journalRecords(wb, cs, new JournalStyles())!.length === 0)).toBe(true)
      cmd.endQuickLook(wb)
      expect(seen).toHaveLength(2)
    }
  })

  it('is calculated, and one look replaces the other', () => {
    const { wb, id } = book()
    cmd.quickLook(wb, id, R('A1:B4'), { show: 'totals', kind: 'sum', where: 'below' })
    expect(wb.sheets[0].getValue(4, 1)).toBe(6)
    cmd.quickLook(wb, id, R('A1:B4'), { show: 'totals', kind: 'average', where: 'below' })
    expect(wb.sheets[0].getValue(4, 1)).toBe(2)
    cmd.endQuickLook(wb)
    expect(wb.sheets[0].getCell(4, 1)).toBeUndefined()
  })

  it('goes before any change, undo or save', async () => {
    const { wb, id } = book(), look: QuickLook = { show: 'totals', kind: 'sum', where: 'below' }
    cmd.quickLook(wb, id, R('A1:B4'), look)
    cmd.setCellInput(wb, id, 6, 0, 'x')
    expect(wb.sheets[0].getCell(4, 1)).toBeUndefined()
    wb.undo()
    expect(wb.sheets[0].getCell(6, 0)).toBeUndefined()
    cmd.quickLook(wb, id, R('A1:B4'), look)
    wb.redo()
    expect([wb.sheets[0].getCell(4, 1), wb.sheets[0].getValue(6, 0)]).toEqual([undefined, 'x'])
    wb.undo()
    cmd.quickLook(wb, id, R('A1:B4'), look)
    expect((await importXlsx(await exportXlsx(wb))).sheets[0].getCell(4, 1)).toBeUndefined()
  })

  it('shows nothing where the choice would fail, on a protected sheet, or for too much', () => {
    const { wb, id, seen } = book()
    cmd.setCellInput(wb, id, 4, 1, 'data')
    const n = seen.length
    const quiet = () => seen.slice(n).every((cs) => cs.rolledBack)
    expect(cmd.quickLook(wb, id, R('A1:B4'), { show: 'totals', kind: 'sum', where: 'below' })).toBe(false)
    expect(cmd.quickLook(wb, id, R('D1:E9'), { show: 'table' })).toBe(false)
    expect(quiet()).toBe(true)
    wb.undo()
    wb.setSheetProp(id, 'protection', { enabled: true } as never)
    expect(cmd.quickLook(wb, id, R('A1:B4'), { show: 'totals', kind: 'sum', where: 'below' })).toBe(false)
    expect(wb.sheets[0].getCell(4, 1)).toBeUndefined()
  })
})
