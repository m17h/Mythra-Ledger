import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
import * as cmd from '../commands'

describe('string table reclamation', () => {
  it('overwritten text does not accumulate in the table', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let i = 0; i < 200_000; i++) wb.setCell(s.id, i % 100, 0, { value: `distinct string number ${i} ${'x'.repeat(100)}` })
    })
    expect(s.cells.strings.list.length).toBeLessThan(140_000)
    s.cells.compactStrings()
    expect(s.cells.strings.list.length).toBe(100)
    for (let r = 0; r < 100; r++) expect(s.getValue(r, 0)).toBe(`distinct string number ${199_900 + r} ${'x'.repeat(100)}`)
  })

  it('keeps the strings of columns held by undo history valid across a compaction', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let r = 0; r < 50; r++) wb.setCell(s.id, r, 1, { value: `B${r}` })
      wb.setCell(s.id, 0, 2, { value: 'C1' })
    })
    cmd.deleteCols(wb, s.id, 1, 1) // column B's chunks now live in the undo entry
    wb.withoutHistory(() => {
      for (let i = 0; i < 1000; i++) wb.setCell(s.id, 5, 5, { value: `noise ${i}` })
    })
    s.cells.compactStrings()
    expect(s.cells.strings.list.length).toBeLessThan(60)
    expect(s.getValue(0, 1)).toBe('C1')
    wb.undo()
    for (let r = 0; r < 50; r++) expect(s.getValue(r, 1)).toBe(`B${r}`)
    expect(s.getValue(0, 2)).toBe('C1')
    wb.redo()
    s.cells.compactStrings()
    wb.undo()
    expect(s.getValue(49, 1)).toBe('B49')
  })
})
