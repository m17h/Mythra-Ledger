import { describe, expect, it } from 'vitest'
import { createEngine } from '../engine'
import { Workbook } from '../model/workbook'
import * as cmd from './index'

function setup(calcMode: 'automatic' | 'manual' = 'automatic') {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  cmd.setCellInput(wb, s.id, 0, 0, '=SEQUENCE(3)*2')
  cmd.setCellInput(wb, s.id, 0, 2, '=SUM(A1#)')
  cmd.formatRange(wb, s.id, { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }, { font: { bold: true } })
  if (calcMode === 'manual') wb.setWorkbookProps({ ...wb.props, calcMode })
  return { wb, s }
}
const col = (s: { getValue(r: number, c: number): unknown }) => [0, 1, 2, 3].map((r) => s.getValue(r, 0))

describe('duplicating a sheet with a dynamic array', () => {
  for (const mode of ['automatic', 'manual'] as const)
    it(`spills again in the copy (${mode} calculation)`, () => {
      const { wb, s } = setup(mode)
      const copy = cmd.duplicateSheet(wb, s.id)
      expect(col(copy)).toEqual([2, 4, 6, null])
      expect(copy.getValue(0, 2)).toBe(12)
      expect(copy.getCell(1, 0)?.spillParent).toEqual({ row: 0, col: 0 })
      expect(wb.styles.get(copy.styleIdAt(1, 0)).font?.bold).toBe(true)
      expect(col(s)).toEqual([2, 4, 6, null])
      wb.undo()
      expect(wb.sheets).toHaveLength(1)
      expect(col(s)).toEqual([2, 4, 6, null])
      wb.redo()
      expect(col(wb.sheets[1])).toEqual([2, 4, 6, null])
    })

  it('keeps a real obstruction blocking the spill', () => {
    const { wb, s } = setup()
    cmd.setCellInput(wb, s.id, 2, 0, 'x')
    const copy = cmd.duplicateSheet(wb, s.id)
    expect(copy.getValue(0, 0)).toMatchObject({ code: '#SPILL!' })
    expect(copy.getValue(2, 0)).toBe('x')
  })
})
