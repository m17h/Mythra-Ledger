import { afterEach, expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { registerAnalysisActions } from './analysisActions'
import { docHostEnabled } from '../host/flag'
registerAnalysisActions()
afterEach(() => { vi.useRealTimers(); useDoc.getState().setWorkbook(new Workbook()) })
function fixture() {
  const wb = new Workbook(), sheet = wb.sheets[0]
  cmd.setRangeInputs(wb, sheet.id, { row: 0, col: 0 }, [['Category', 'Value'], ['A', 10], ['B', 20]])
  const p = cmd.createPivot(wb, { source: { sheetId: sheet.id, range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } } }, newSheet: true, location: { row: 0, col: 0 }, rows: [{ field: 'Category' }], values: [{ field: 'Value', agg: 'sum' }] })
  cmd.updatePivot(wb, p.sheetId, p.pivot.id, { autoRefresh: true })
  useDoc.getState().setWorkbook(wb)
  return { wb, sheet, output: wb.getSheet(p.sheetId)! }
}
it.skipIf(docHostEnabled())('refreshes cross-sheet source edits at coordinates covered by the output', () => {
  vi.useFakeTimers(); const { wb, sheet, output } = fixture()
  cmd.setCellInput(wb, sheet.id, 1, 1, '99'); vi.runAllTimers()
  expect(output.getValue(1, 1)).toBe(99)
})
it.skipIf(docHostEnabled())('cancels queued work on replacement, even without a replacement edit', () => {
  vi.useFakeTimers(); const { wb, sheet, output } = fixture()
  cmd.setCellInput(wb, sheet.id, 1, 1, '99')
  expect(vi.getTimerCount()).toBe(1)
  useDoc.getState().setWorkbook(new Workbook())
  expect(vi.getTimerCount()).toBe(0)
  vi.runAllTimers(); expect(output.getValue(1, 1)).toBe(10)
})
