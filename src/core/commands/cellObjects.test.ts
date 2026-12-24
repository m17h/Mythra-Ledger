/** Objects go with cut, copied, filled, sorted, inserted and deleted cells: what Excel did with the same sheet (2026-12-24). */
import { beforeEach, describe, expect, it } from 'vitest'
import * as cmd from '.'
import { autoFill, fillDown, fillRight } from './fill'
import * as obj from './objects'
import { applyAutoFilter } from './filter'
import { createEngine } from '../engine'
import { formatAddress, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import type { Placement } from '../shapes/types'

const R = (a: string) => parseRange(a)!
let wb: Workbook, s: Sheet

/** Columns 64 px wide, rows 20 px high. */
beforeEach(() => {
  wb = new Workbook()
  wb.engine = createEngine(wb)
  s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: 8 }, (_, i) => [8 - i, `v${i + 1}`]))
  const w = s.props.defaultColWidth, h = s.props.defaultRowHeight
  const shape = (name: string, x: number, y: number, bw: number, bh: number, placement: Placement = 'moveAndSize') => {
    const id = obj.addShape(wb, s.id, { kind: 'shape', name, geom: { preset: 'rect' } }, { x, y, w: bw, h: bh })
    obj.updateObjects(wb, s.id, [{ id, placement }])
  }
  shape('in1', w + 5, h + 2, 25, 10)
  shape('in2', w + 5, 2 * h + 2, 25, 10, 'move')
  shape('in3', w + 5, 3 * h + 2, 25, 10, 'free')
  shape('rows56', w + 5, 4 * h + 10, 25, 14)
  shape('BC7', 2 * w - 12, 6 * h + 2, 25, 10)
  shape('fill8', w, 7 * h, w, h)
})
/** "in1 B2:B2, …": the corners as Excel names them (an edge on a line belongs to the next cell). */
const at = (sheet = s, only?: RegExp) => (sheet.props.shapes ?? []).filter((x) => !only || only.test(x.name!)).map((x) => `${x.name} ${formatAddress(x.anchor.from)}:${formatAddress(x.anchor.to)}`).join(', ')
const START = 'in1 B2:B2, in2 B3:B3, in3 B4:B4, rows56 B5:B6, BC7 B7:C7, fill8 B8:C9'

describe('objects on cells', () => {
  it('stand where the tests want them', () => expect(at()).toBe(START))

  it('go with sorted rows when they lie on one row, inside the range', () => {
    cmd.sortRange(wb, s.id, R('A1:C8'), [{ col: 0 }])
    expect(at()).toBe('in1 B7:B7, in2 B6:B6, in3 B4:B4, rows56 B5:B6, BC7 B2:C2, fill8 B8:C9')
    wb.undo()
    expect(at()).toBe(START)
    cmd.sortRange(wb, s.id, R('A1:B8'), [{ col: 0 }])
    expect(at()).toBe('in1 B7:B7, in2 B6:B6, in3 B4:B4, rows56 B5:B6, BC7 B7:C7, fill8 B8:C9')
    wb.undo()
    cmd.sortRange(wb, s.id, R('A1:A8'), [{ col: 0 }])
    expect(at()).toBe(START)
  })
  it('go with sorted columns', () => {
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[3, 2, 1]])
    cmd.sortRange(wb, s.id, R('A1:C8'), [{ col: 0 }], false, { leftToRight: true })
    expect(at(s, /in1|BC7/)).toBe('in1 B2:B2, BC7 B7:C7')
    cmd.sortRange(wb, s.id, R('B1:C8'), [{ col: 0, descending: true }], false, { leftToRight: true })
    expect(at(s, /in1|BC7/)).toBe('in1 C2:C2, BC7 B7:C7')
  })
  it('stay with hidden rows, which a sort leaves in place', () => {
    wb.setRowHidden(s.id, 2, true)
    cmd.sortList(wb, s.id, { range: R('A1:C8'), header: false, keys: [{ col: 0 }] })
    expect(at(s, /in1|in2|BC7/)).toBe('in1 B7:B7, in2 B3:B3, BC7 B2:C2')
  })

  it('go with cut cells, also when only a part lies on them', () => {
    cmd.moveRange(wb, s.id, R('B1:B8'), s.id, R('E11').start)
    expect(at()).toBe('in1 E12:E12, in2 E13:E13, in3 B4:B4, rows56 E15:E16, BC7 E17:F17, fill8 E18:F19')
    wb.undo()
    expect(at()).toBe(START)
    cmd.moveRange(wb, s.id, R('B6:B8'), s.id, R('E11').start)
    expect(at()).toBe('in1 B2:B2, in2 B3:B3, in3 B4:B4, rows56 E10:E11, BC7 E12:F12, fill8 E13:F14')
    wb.undo()
    // The right edge of fill8 only touches column C.
    cmd.moveRange(wb, s.id, R('C6:C8'), s.id, R('E11').start)
    expect(at()).toBe('in1 B2:B2, in2 B3:B3, in3 B4:B4, rows56 B5:B6, BC7 D12:E12, fill8 B8:C9')
  })
  it('take the size of larger cells, unless they only move', () => {
    wb.setColWidth(s.id, 4, 200)
    const width = (n: string) => { const x = s.props.shapes!.find((q) => q.name === n)!; return cmd.objectSize(wb, s.id, x.id)!.w }
    const before = width('BC7')
    cmd.moveRange(wb, s.id, R('B1:B8'), s.id, R('E11').start)
    expect(width('BC7')).toBe(before + 200 - s.props.defaultColWidth)
    expect(width('in2')).toBe(25)
  })
  it('go to another sheet with them', () => {
    const t = cmd.addSheet(wb, 'Other')
    cmd.moveRange(wb, s.id, R('A1:C8'), t.id, R('C3').start)
    expect(at()).toBe('in3 B4:B4')
    expect(at(t)).toBe('in1 D4:D4, in2 D5:D5, rows56 D7:D8, BC7 D9:E9, fill8 D10:E11')
    wb.undo()
    expect([at(), at(t)]).toEqual([START, ''])
    wb.redo()
    expect(at(t, /in1/)).toBe('in1 D4:D4')
  })
  it('do not cover or replace objects at the destination', () => {
    obj.addShape(wb, s.id, { kind: 'shape', name: 'there', geom: { preset: 'rect' } }, { x: 4 * s.props.defaultColWidth + 3, y: 11 * s.props.defaultRowHeight + 2, w: 20, h: 8 })
    cmd.moveRange(wb, s.id, R('B1:B8'), s.id, R('E11').start)
    expect(at(s, /there|in1/)).toBe('in1 E12:E12, there E12:E12')
  })

  const copy = (from: string, to: string, options = {}, sheet = s) => cmd.pasteSpecial(wb, sheet.id, R(to), cmd.withObjects(wb, cmd.copyRanges(wb, s.id, [R(from)])), options)
  it('are copied with cells, once for every place', () => {
    copy('B1:B8', 'E11')
    expect(at()).toBe(`${START}, in1 E12:E12, in2 E13:E13, rows56 E15:E16, BC7 E17:F17, fill8 E18:F19`)
    expect(new Set(s.props.shapes!.map((x) => x.id)).size).toBe(11)
    wb.undo()
    copy('B2', 'E2:E4')
    expect(at()).toBe(`${START}, in1 E2:E2, in1 E3:E3, in1 E4:E4`)
    wb.undo()
    const t = cmd.addSheet(wb, 'Other')
    copy('B1:B8', 'C2', {}, t)
    expect(at(t)).toBe('in1 C3:C3, in2 C4:C4, rows56 C6:C7, BC7 C8:D8, fill8 C9:D10')
    expect(at()).toBe(START)
  })
  it('are left out by the choices of Paste Special', () => {
    for (const o of [{ what: 'values' }, { what: 'formats' }, { what: 'formulas' }, { what: 'noBorders' }, { what: 'columnWidths' }, { what: 'allMergingConditionalFormats' }, { transpose: true }, { skipBlanks: true }, { operation: 'add' }]) copy('B1:B8', 'E11', o)
    expect(at()).toBe(START)
  })
  it('of rows a filter hides are not copied', () => {
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['n', 'v']])
    applyAutoFilter(wb, s.id, { range: R('A1:B8'), columns: { 0: { custom: [{ operator: 'greaterThan', value: '5' }] } } })
    expect([...s.hiddenRows].map((r) => r + 1)).toEqual([4, 5, 6, 7, 8])
    copy('A1:B8', 'E20')
    expect(at(s, /./).split(', ').slice(6)).toEqual(['in1 F21:F21', 'in2 F22:F22'])
  })
  it('are copied as they were when the cells were', () => {
    const clip = cmd.withObjects(wb, cmd.copyRanges(wb, s.id, [R('B2')]))
    obj.deleteObjects(wb, s.id, s.props.shapes!.map((x) => x.id))
    cmd.pasteSpecial(wb, s.id, R('E5'), clip)
    expect(at()).toBe('in1 E5:E5')
  })

  it('are filled: on every whole repetition of the source', () => {
    autoFill(wb, s.id, R('B2:B3'), R('B2:B6'))
    expect(at()).toBe(`${START}, in1 B4:B4, in2 B5:B5`)
    wb.undo()
    fillRight(wb, s.id, R('B2:E2'))
    expect(at()).toBe(`${START}, in1 C2:C2, in1 D2:D2, in1 E2:E2`)
    wb.undo()
    fillDown(wb, s.id, R('B2:B6'))
    expect(at(s, /in1/).split(', ')).toHaveLength(5)
    wb.undo()
    // Nobody wants a million pictures.
    fillDown(wb, s.id, R('B2:B5000'))
    expect(at()).toBe(START)
  })

  it('move with inserted and deleted cells', () => {
    cmd.insertCells(wb, s.id, R('B3'), 'down')
    expect(at()).toBe('in1 B2:B2, in2 B4:B4, in3 B4:B4, rows56 B6:B7, BC7 B8:C8, fill8 B9:C10')
    wb.undo()
    cmd.insertCells(wb, s.id, R('A2:A8'), 'right')
    expect(at()).toBe('in1 C2:C2, in2 C3:C3, in3 B4:B4, rows56 C5:C6, BC7 C7:D7, fill8 C8:D9')
    wb.undo()
    cmd.deleteCells(wb, s.id, R('B2'), 'up')
    expect(at()).toBe('in2 B2:B2, in3 B4:B4, rows56 B4:B5, BC7 B6:C6, fill8 B7:C8')
    wb.undo()
    cmd.deleteCells(wb, s.id, R('A2:A4'), 'left')
    expect(at()).toBe('in1 A2:A2, in2 A3:A3, in3 B4:B4, rows56 B5:B6, BC7 B7:C7, fill8 B8:C9')
    wb.undo()
    // Rows 2 and 3, cut and inserted before row 9.
    cmd.moveLines(wb, s.id, 'row', 1, 2, 8)
    expect(at()).toBe('in1 B7:B7, in2 B8:B8, in3 B4:B4, rows56 B3:B4, BC7 B5:C5, fill8 B6:C7')
  })

  it('go as a group, and not from under a protected sheet', () => {
    const id = (n: string) => s.props.shapes!.find((x) => x.name === n)!.id
    obj.groupObjects(wb, s.id, [id('in1'), id('in2')], 'grp')
    obj.updateObjects(wb, s.id, [{ id: 'grp', placement: 'moveAndSize' }])
    const t = cmd.addSheet(wb, 'Other')
    cmd.moveRange(wb, s.id, R('B2:B3'), t.id, R('C5').start)
    expect(s.props.shapes!.map((x) => x.name)).toEqual(['in3', 'rows56', 'BC7', 'fill8'])
    expect(t.props.shapes!.map((x) => [x.kind, x.group === undefined])).toEqual([['group', true], ['shape', false], ['shape', false]])
    wb.undo()
    cmd.formatRange(wb, s.id, R('A1:H30'), { protection: { locked: false } })
    cmd.protectSheet(wb, s.id)
    cmd.moveRange(wb, s.id, R('B1:B8'), s.id, R('E11').start)
    expect(at(s, /rows56/)).toBe('rows56 B5:B6')
  })
})
