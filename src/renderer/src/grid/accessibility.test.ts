import { expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { gridAnnouncement } from './accessibility'
it('announces address, formatted value and selection without materializing cells', () => {
  const workbook = new Workbook(), sheet = workbook.sheets[0]
  sheet.cells.set(0, { value: 12.5, styleId: workbook.styles.intern({ numberFormat: '0.00' }) })
  const get = vi.spyOn(sheet.cells, 'get').mockImplementation(() => { throw Error('promoting') })
  const range = { start: { row: 0, col: 0 }, end: { row: 4, col: 1 } }
  expect(gridAnnouncement({ workbook, activeSheetId: sheet.id, selection: { active: range.start, ranges: [range] } })).toContain('A1: 12.50; selected A1:B5')
  expect(get).not.toHaveBeenCalled()
})
