import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'

function continued(setup: (wb: Workbook) => void) {
  const wb = new Workbook()
  setup(wb)
  const s = wb.sheets[0]
  wb.transact('Edit', () => wb.setCell(s.id, 0, 0, { value: 1 }))
  const token = wb.historyToken
  wb.transactInto(token, 'Refresh', () => wb.setCell(s.id, 0, 1, { value: 'derived from 1' }))
  return { wb, s }
}

describe('transactInto', () => {
  it('joins the previous step even when the history keeps one step', () => {
    const { wb, s } = continued((wb) => (wb.maxHistory = 1))
    expect(wb.undoLabel).toBe('Edit')
    expect(wb.undo()).toBe(true)
    expect(s.getValue(0, 0)).toBe(null)
    expect(s.getValue(0, 1)).toBe(null)
    expect(wb.canUndo).toBe(false)
    wb.redo()
    expect(s.getValue(0, 1)).toBe('derived from 1')
  })

  it('joins the previous step under a tiny byte budget', () => {
    const { wb, s } = continued((wb) => (wb.maxHistoryBytes = 1))
    expect(wb.undoLabel).toBe('Edit')
    wb.undo()
    expect(s.getValue(0, 0)).toBe(null)
    expect(s.getValue(0, 1)).toBe(null)
  })

  it('still trims older steps after merging', () => {
    const wb = new Workbook()
    wb.maxHistory = 2
    const s = wb.sheets[0]
    for (let i = 0; i < 3; i++) wb.transact(`E${i}`, () => wb.setCell(s.id, i, 0, { value: i }))
    wb.transactInto(wb.historyToken, 'R', () => wb.setCell(s.id, 9, 0, { value: 'r' }))
    let n = 0
    while (wb.undo()) n++
    expect(n).toBe(2)
    expect(s.getValue(9, 0)).toBe(null)
    expect(s.getValue(0, 0)).toBe(0)
  })
})
