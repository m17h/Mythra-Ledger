/** "All rows from here to the end are hidden": one setting of the sheet, in files zeroHeight. */
import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { exportXlsx, importXlsx } from '../io/xlsx'
import JSZip from 'jszip'
import { MAX_ROWS, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { Axis } from '../model/axis'
import { sheetAxes } from '../shapes/place'

const LAST = MAX_ROWS - 1
function book() {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: 12 }, (_, i) => [i + 1]))
  return { wb, s, spans: () => s.hiddenRows.spans(0, LAST).map(([a, b]) => `${a + 1}-${b === LAST ? 'end' : b + 1}`) }
}

describe('rows hidden to the end of the sheet', () => {
  it('hiding, showing some and all of them, with undo', () => {
    const { wb, s, spans } = book()
    cmd.setHidden(wb, s.id, 'row', 9, LAST, true)
    expect([s.props.hiddenFrom, s.hiddenRows.size, s.hiddenRows.has(500000), s.rowHeight(11), spans()]).toEqual([9, 0, true, 0, ['10-end']])
    cmd.setHidden(wb, s.id, 'row', 14, 15, false)
    expect(spans()).toEqual(['10-14', '17-end'])
    cmd.setHidden(wb, s.id, 'row', 2, 3, true)
    cmd.setHidden(wb, s.id, 'row', 0, LAST, false)
    expect(spans()).toEqual([])
    wb.undo(); wb.undo()
    expect(spans()).toEqual(['10-14', '17-end'])
    wb.undo()
    expect(spans()).toEqual(['10-end'])
    wb.undo()
    expect(spans()).toEqual([])
  })
  it('a file with such rows keeps everything else of its sheet', async () => {
    const { wb, s } = book(), R = (a: string) => parseRange(a)!
    cmd.mergeCells(wb, s.id, R('C1:D2'))
    cmd.setHidden(wb, s.id, 'row', 20, LAST, true)
    wb.setSheetProp(s.id, 'conditionalFormats', [{ id: 'cf', ranges: [R('A1:A9')], rules: [{ type: 'blanks', style: { font: { bold: true } } }], priority: 1 }])
    wb.setSheetProp(s.id, 'dataValidations', [{ id: 'dv', ranges: [R('B1:B9')], type: 'whole', operator: 'greaterThan', formula1: '3' }] as never)
    wb.setSheetProp(s.id, 'charts', [{ id: 'k', type: 'column', series: [{ values: 'Sheet1!$A$1:$A$9' }], anchor: { from: R('E2').start, to: R('J9').start } }])
    cmd.createTable(wb, s.id, R('F12:G14'))
    const bytes = await exportXlsx(wb)
    for (const again of [await importXlsxFast(bytes), await importXlsx(bytes)]) {
      const p = again.sheets[0].props
      expect([p.hiddenFrom, p.merges.length, p.conditionalFormats.length, p.dataValidations.length, p.charts.length, p.tables.length]).toEqual([20, 1, 1, 1, 1, 1])
    }
  })
  it('the grid ends there', () => {
    const { wb, s } = book()
    cmd.setHidden(wb, s.id, 'row', 9, LAST, true)
    const rows = sheetAxes(s).rows as Axis
    expect([rows.total, rows.nextVisible(9), rows.size(9), rows.offset(LAST)]).toEqual([9 * 20, MAX_ROWS, 0, 9 * 20])
  })
  it('moves with inserted and deleted rows', () => {
    const { wb, s, spans } = book()
    cmd.setHidden(wb, s.id, 'row', 9, LAST, true)
    cmd.insertRows(wb, s.id, 2, 3)
    expect(spans()).toEqual(['13-end'])
    cmd.deleteRows(wb, s.id, 0, 5)
    expect(spans()).toEqual(['8-end'])
    cmd.deleteRows(wb, s.id, 5, 5)
    expect(spans()).toEqual(['6-end'])
    wb.undo(); wb.undo(); wb.undo()
    expect(spans()).toEqual(['10-end'])
  })
  it('needs the permission to format rows on a protected sheet', () => {
    const { wb, s } = book()
    cmd.protectSheet(wb, s.id, [])
    expect(() => cmd.setHidden(wb, s.id, 'row', 9, LAST, true)).toThrow()
    expect(s.props.hiddenFrom).toBeUndefined()
  })
  for (const [name, load] of [['classic', importXlsx], ['fast', importXlsxFast]] as const)
    it(`survives in files (${name} import)`, async () => {
      const { wb, s, spans } = book()
      cmd.setHidden(wb, s.id, 'row', 9, LAST, true)
      cmd.setHidden(wb, s.id, 'row', 3, 3, true)
      cmd.setSheetView(wb, s.id, { hideOutline: true })
      const bytes = await exportXlsx(wb), zip = await JSZip.loadAsync(bytes), xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
      expect(xml).toMatch(/<sheetFormatPr [^>]*zeroHeight="1"/)
      expect(xml).toContain('showOutlineSymbols="0"')
      expect(xml).toMatch(/<row r="12" hidden="1">/)
      const back = await load(bytes), t = back.sheets[0]
      expect(t.hiddenRows.spans(0, LAST).map(([a, b]) => `${a + 1}-${b === LAST ? 'end' : b + 1}`)).toEqual(spans())
      expect([t.props.hiddenFrom, t.props.hideOutline, t.getValue(10, 0)]).toEqual([9, true, 11])
      // A file that hides rows by not listing them.
      zip.file('xl/worksheets/sheet1.xml', xml.replace('<row r="4"', '<row r="4" x="1"').replace(/<row r="6"[^>]*>.*?<\/row>/, ''))
      const other = (await load(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]
      expect(other.hiddenRows.spans(0, LAST)).toEqual([[3, 3], [5, 5], [9, LAST]])
    })
})
