import { describe, expect, it } from 'vitest'
import { parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { exportXlsx, importXlsx } from '../io'
import { openXml } from '../io/ooxml'
import { addCheckbox, BAG_PART, BAG_XML, readBag } from '../io/featureBag'
import * as cmd from './index'
import { autoFill } from './fill'

const setup = () => {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0], r = (t: string) => [parseRange(t)!], id = s.id
  return { wb, s, r, id, box: (row: number, col: number) => !!wb.styles.get(s.styleIdAt(row, col)).checkbox, val: (row: number, col: number) => s.getValue(row, col) }
}

describe('checkboxes in cells', () => {
  it('fill empty cells with FALSE and leave the others', () => {
    const { wb, id, r, box, val } = setup()
    cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [['text'], [5], ['=1=1']])
    cmd.insertCheckboxes(wb, id, r('A1:A5'))
    expect([0, 1, 2, 3, 4].map((i) => val(i, 0))).toEqual(['text', 5, true, false, false])
    expect([0, 1, 2, 3, 4].every((i) => box(i, 0))).toBe(true)
    wb.undo()
    expect(val(3, 0)).toBeNull()
    expect(box(3, 0)).toBe(false)
  })
  it('turn together, ticked first; formulas stay', () => {
    const { wb, id, r, val } = setup()
    cmd.setCellInput(wb, id, 2, 0, '=1=2')
    cmd.insertCheckboxes(wb, id, r('A1:A3'))
    cmd.toggleCheckboxes(wb, id, r('A1'))
    expect([0, 1, 2].map((i) => val(i, 0))).toEqual([true, false, false])
    cmd.toggleCheckboxes(wb, id, r('A1:A3'))
    expect([0, 1, 2].map((i) => val(i, 0))).toEqual([true, true, false])
    cmd.toggleCheckboxes(wb, id, r('A1:A3'))
    expect([0, 1].map((i) => val(i, 0))).toEqual([false, false])
    wb.undo()
    expect([0, 1].map((i) => val(i, 0))).toEqual([true, true])
  })
  it('are unticked by Delete, and gone by the next one', () => {
    const { wb, id, r, box, val } = setup()
    cmd.insertCheckboxes(wb, id, r('A1:A2'))
    cmd.setCellInput(wb, id, 0, 1, 'x')
    cmd.toggleCheckboxes(wb, id, r('A1'))
    cmd.deleteContents(wb, id, r('A1:B2'))
    expect([val(0, 0), val(1, 0), val(0, 1)]).toEqual([false, false, null])
    expect(box(0, 0)).toBe(true)
    cmd.deleteContents(wb, id, r('A1:B2'))
    expect([val(0, 0), val(1, 0)]).toEqual([null, null])
    expect(box(0, 0)).toBe(false)
  })
  it('go along with filling, sorting, whole columns and cell styles; Clear Formats removes them', () => {
    const { wb, id, r, box, val, s } = setup()
    cmd.insertCheckboxes(wb, id, r('A1'))
    autoFill(wb, id, parseRange('A1')!, parseRange('A1:A3')!)
    expect([box(2, 0), val(2, 0)]).toEqual([true, false])
    cmd.applyCellStyle(wb, id, r('A2'), 'Good')
    expect(box(1, 0)).toBe(true)
    cmd.clearRange(wb, id, parseRange('A2')!, 'formats')
    expect([box(1, 0), val(1, 0)]).toEqual([false, false])
    cmd.insertCheckboxes(wb, id, r('C1:C1048576'))
    expect(wb.styles.get(s.colStyles.get(2)).checkbox).toBe(true)
    expect(s.cells.size).toBeLessThan(20)
    cmd.deleteContents(wb, id, r('C1:C1048576'))
    expect(box(500, 2)).toBe(false)
  })
  it('are saved the way Excel does it and come back, through both importers', async () => {
    const { wb, id, r } = setup()
    cmd.insertCheckboxes(wb, id, r('A1:A2'))
    cmd.toggleCheckboxes(wb, id, r('A2'))
    cmd.formatRange(wb, id, parseRange('A2')!, { font: { bold: true } })
    const bytes = await exportXlsx(wb), { zip } = await openXml(bytes)
    expect(await zip.file(BAG_PART)!.async('string')).toBe(BAG_XML)
    expect(await zip.file('xl/styles.xml')!.async('string')).toMatch(/<extLst><ext uri="\{C7286773-470A-42A8-94C5-96B5CB345126\}"[^>]*><xfpb:xfComplement i="0"\/><\/ext><\/extLst><\/xf>/)
    const back = await importXlsx(bytes), s = back.sheets[0] // compares the two importers
    expect([0, 1].map((i) => [back.styles.get(s.styleIdAt(i, 0)).checkbox, s.getValue(i, 0)])).toEqual([[true, false], [true, true]])
    expect(back.preserved).toBeUndefined()
    expect((await openXml(await exportXlsx(setup().wb))).zip.file(BAG_PART)).toBeNull()
  })
  it("get an entry in a file's own bag beside what is unknown there", async () => {
    const other = BAG_XML.replace('type="Checkbox"', 'type="Slider"')
    expect(readBag(BAG_XML)).toEqual({ count: 1, checkbox: 0, plain: true })
    expect(readBag(other)).toEqual({ count: 1, plain: false })
    expect(readBag(addCheckbox(other))).toEqual({ count: 2, checkbox: 1, plain: false })
    const { wb, id, r } = setup()
    cmd.insertCheckboxes(wb, id, r('A1'))
    const { zip } = await openXml(await exportXlsx(wb))
    zip.file(BAG_PART, other)
    const file = await importXlsx(await zip.generateAsync({ type: 'uint8array' })), s = file.sheets[0]
    createEngine(file)
    expect(file.styles.get(s.styleIdAt(0, 0)).checkbox).toBeUndefined()
    cmd.insertCheckboxes(file, s.id, r('B1'))
    const out = await openXml(await exportXlsx(file)), bag = Object.keys(out.zip.files).find((n) => /featurePropertyBag\.xml$/.test(n))!, styles = await out.zip.file('xl/styles.xml')!.async('string')
    expect(readBag(await out.zip.file(bag)!.async('string'))).toEqual({ count: 2, checkbox: 1, plain: false })
    expect(styles).toContain('xfComplement i="0"')
    expect(styles).toContain('xfComplement i="1"')
  })
})
