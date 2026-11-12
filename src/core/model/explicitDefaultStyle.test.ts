/**
 * A cell set back to the default (Normal) style inside a formatted row or column keeps overriding
 * that line style (Excel stores s="0" on the cell) — through insert/delete/sort, undo/redo and
 * save/reopen.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import { MAX_ROWS } from './address'
import * as cmd from '../commands'
import { exportXlsx, importXlsx } from '../io/xlsx'

const bold = (wb: Workbook, row: number, col: number) => !!wb.styles.get(wb.sheets[0].styleIdAt(row, col)).font?.bold
const colB = { start: { row: 0, col: 1 }, end: { row: MAX_ROWS - 1, col: 1 } }
const at = (row: number, col = 1) => ({ start: { row, col }, end: { row, col } })

function setup(): Workbook {
  const wb = new Workbook()
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[3, 'x'], [1, 'y'], [2, 'z'], [5, 'w'], [4, 'v'], [6, 'u']])
  cmd.formatRange(wb, s.id, colB, { font: { bold: true } })
  cmd.formatRange(wb, s.id, at(4), { font: { bold: undefined } }) // Cell Styles › Normal on B5
  cmd.clearRange(wb, s.id, at(7), 'formats') // Clear Formats on the empty B8
  return wb
}

describe('explicit default style', () => {
  it('overrides the column style', () => {
    const wb = setup()
    expect(bold(wb, 3, 1)).toBe(true)
    expect(bold(wb, 4, 1)).toBe(false)
    expect(bold(wb, 7, 1)).toBe(false)
    expect(bold(wb, 8, 1)).toBe(true)
    expect(wb.styles.intern({})).toBe(0)
  })

  it('survives insert / delete / sort and their undo', () => {
    const wb = setup()
    const s = wb.sheets[0]
    cmd.insertRows(wb, s.id, 0, 2)
    expect(bold(wb, 6, 1)).toBe(false)
    cmd.deleteRows(wb, s.id, 0, 3)
    expect(bold(wb, 3, 1)).toBe(false)
    wb.undo()
    wb.undo()
    expect(bold(wb, 4, 1)).toBe(false)
    // B5 holds 'v' (A5 = 4); sorting A1:B6 by A moves that row to position 4 (rows 3,1,2,5,4,6 -> 1..6)
    cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 5, col: 1 } }, [{ col: 0 }])
    expect(s.getValue(3, 1)).toBe('v')
    expect(bold(wb, 3, 1)).toBe(false)
    expect(bold(wb, 4, 1)).toBe(true)
    wb.undo()
    expect(bold(wb, 4, 1)).toBe(false)
    wb.redo()
    expect(bold(wb, 3, 1)).toBe(false)
  })

  // Export writes B5 without s (style 0) inside the bold column, as Excel does; import maps such a
  // cell to wb.ownStyleId(sheet, row, col, 0). Empty B8 is written as <c r="B8"/>.
  it('survives save and reopen', async () => {
    const wb = setup()
    const back = await importXlsx(await exportXlsx(wb))
    expect(bold(back, 3, 1)).toBe(true)
    expect(bold(back, 4, 1)).toBe(false)
    expect(bold(back, 7, 1)).toBe(false)
  })
})

describe('styleId 0 means no own style in every kind of slot', () => {
  it('an object cell holding styleId 0 does not mask the row style (like a typed cell)', async () => {
    const { Workbook } = await import('./workbook')
    const wb = new Workbook()
    const s = wb.sheets[0]
    const bold = wb.styles.intern({ font: { bold: true } })
    wb.setRowStyle(s.id, 0, bold)
    s.cells.set(0, { value: null, formula: '1+1', styleId: 0 }) // e.g. written by an importer or the engine
    s.cells.set(1, { value: 5, styleId: 0 })
    s.cells.set(2, { value: { type: 'error', code: '#N/A' }, styleId: 0 })
    expect(s.styleIdAt(0, 0)).toBe(bold)
    expect(s.styleIdAt(0, 1)).toBe(bold)
    expect(s.styleIdAt(0, 2)).toBe(bold)
    expect(s.cells.styleIdOf(0, 0)).toBeUndefined()
    const own = wb.ownStyleId(s, 0, 0, 0)
    expect(wb.styles.isExplicitDefault(own)).toBe(true)
    s.cells.set(0, { value: null, formula: '1+1', styleId: own })
    expect(s.styleIdAt(0, 0)).toBe(own)
  })
})
