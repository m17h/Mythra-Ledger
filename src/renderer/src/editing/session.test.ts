import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { beginEdit, commitEdit } from './session'

describe('formatted editing text', () => {
  let wb: Workbook
  beforeEach(() => {
    wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
    useUi.setState({ editing: null, dialog: null, clip: null })
  })

  it.each([
    ['1/2/2024', '1/2/2024'],
    ['1:30 PM', '1:30:00 PM'],
    ['5%', '5%']
  ])('edits %s in its effective format without changing the stored value', async (input, expected) => {
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, input)
    const value = s.getValue(0, 0)
    const token = wb.historyToken
    beginEdit()
    expect(useUi.getState().editing?.text).toBe(expected)
    await commitEdit(null)
    expect(s.getValue(0, 0)).toBe(value)
    expect(wb.historyToken).toBe(token)
  })

  it('makes a column wide enough for a date typed into it, in one undo step', async () => {
    const s = useDoc.getState().workbook.sheets[0], width = s.colWidth(0)
    cmd.setColWidths(wb, wb.sheets[0].id, 1, 1, 20)
    for (const col of [0, 1]) {
      useDoc.getState().setSelection({ active: { row: 0, col }, ranges: [{ start: { row: 0, col }, end: { row: 0, col } }] })
      beginEdit({ text: '12/24/2026 11:30', mode: 'enter' })
      await commitEdit(null)
    }
    const now = () => useDoc.getState().workbook.sheets[0]
    expect(now().colWidth(0)).toBeGreaterThan(width)
    expect(now().colWidth(1)).toBe(20)
    useDoc.getState().workbook.undo()
    useDoc.getState().workbook.undo()
    expect([now().colWidth(0), now().getValue(0, 0)]).toEqual([width, null])
  })
})
