import { afterEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { parseRange } from '@core/model/address'
import { shallow } from 'zustand/shallow'
import { useDoc } from './doc'
import { formulaDisplay, nameBoxDisplay, ribbonFormat, sheetTabDisplay } from './selectors'

const original = useDoc.getState().workbook
afterEach(() => useDoc.getState().setWorkbook(original))
describe('display-only snapshots', () => {
  it('keeps ribbon and tab snapshots equal for value-only edits, but not formatting', () => {
    const wb = new Workbook(), sheet = wb.sheets[0]
    useDoc.getState().setWorkbook(wb)
    const before = ribbonFormat(useDoc.getState())
    const tabs = sheetTabDisplay(useDoc.getState())
    cmd.setCellInput(wb, sheet.id, 0, 0, '42')
    expect(shallow(ribbonFormat(useDoc.getState()), before)).toBe(true)
    expect(sheetTabDisplay(useDoc.getState())).toBe(tabs)
    cmd.formatRange(wb, sheet.id, parseRange('A1')!, { font: { bold: true } })
    expect(shallow(ribbonFormat(useDoc.getState()), before)).toBe(false)
    cmd.renameSheet(wb, sheet.id, 'Renamed')
    expect(sheetTabDisplay(useDoc.getState())).not.toBe(tabs)
  })

  it('formula display is unchanged by edits elsewhere, but updates values and protection', () => {
    const wb = new Workbook(), sheet = wb.sheets[0]
    useDoc.getState().setWorkbook(wb)
    cmd.setCellInput(wb, sheet.id, 0, 0, '=1+2')
    const before = formulaDisplay(useDoc.getState())
    cmd.setCellInput(wb, sheet.id, 100, 100, '42')
    expect(formulaDisplay(useDoc.getState())).toBe(before)
    cmd.formatRange(wb, sheet.id, parseRange('A1')!, { protection: { hidden: true } })
    cmd.setSheetProps(wb, sheet.id, { protection: { enabled: true } })
    expect(formulaDisplay(useDoc.getState())).toBe('')
  })

  it('Name Box labels use equality, and follow defined names and point-mode addresses', () => {
    const wb = new Workbook(), sheet = wb.sheets[0]
    useDoc.getState().setWorkbook(wb)
    const before = nameBoxDisplay(useDoc.getState(), null)
    useDoc.getState().setSelection({ active: { row: 0, col: 0 }, ranges: [parseRange('A1:C10')!] })
    expect(nameBoxDisplay(useDoc.getState(), null)).toBe(before)
    wb.setNames([{ name: 'Block', formula: sheet.name + '!A1:C10' }])
    expect(nameBoxDisplay(useDoc.getState(), null)).toBe('Block')
    expect(nameBoxDisplay(useDoc.getState(), { sheetId: sheet.id, row: 10, col: 2 })).toBe('C11')
  })

  it('does not publish equivalent selections or no-op transactions', () => {
    const wb = new Workbook(), sheet = wb.sheets[0]
    useDoc.getState().setWorkbook(wb)
    const prev = useDoc.getState()
    prev.setSelection({ active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] })
    expect(useDoc.getState()).toBe(prev)
    cmd.setCellInput(wb, sheet.id, 0, 0, '42')
    const edited = useDoc.getState()
    cmd.setCellInput(wb, sheet.id, 0, 0, '42')
    expect(useDoc.getState()).toBe(edited)
  })
})
