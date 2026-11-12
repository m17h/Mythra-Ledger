import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { parseRange } from '../model/address'
import { createEngine } from '../engine'
import * as cmd from '.'

const R = (a: string) => parseRange(a)!

/** A2:A3 = {=B2:B3*10} as a legacy (CSE) array. */
function book() {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 1, col: 1 }, [[1], [2]])
  const ar = R('A2:A3')
  wb.transact('array', () => {
    wb.setCell(s.id, 1, 0, { value: null, formula: 'B2:B3*10', arrayRange: ar })
    wb.setCell(s.id, 2, 0, { value: null, formula: 'B2:B3*10', arrayRange: ar })
  })
  return { wb, s }
}

describe('legacy array formulas through cut / paste', () => {
  it('a cut moves the whole array and translates its range', () => {
    const { wb, s } = book()
    expect(s.getValue(2, 0)).toBe(20)
    cmd.moveRange(wb, s.id, R('A2:A3'), s.id, { row: 5, col: 3 })
    expect(s.getCell(5, 3)?.arrayRange).toEqual(R('D6:D7'))
    expect(s.getCell(6, 3)?.arrayRange).toEqual(R('D6:D7'))
    expect(s.getValue(6, 3)).toBe(20)
    expect(s.getCell(1, 0)).toBeUndefined()
    wb.undo()
    expect(s.getCell(2, 0)?.arrayRange).toEqual(R('A2:A3'))
    expect(s.getCell(5, 3)).toBeUndefined()
  })

  it("moving part of an array, or onto part of one, fails before anything changes", () => {
    const { wb, s } = book()
    const label = wb.undoLabel
    expect(() => cmd.moveRange(wb, s.id, R('A2'), s.id, { row: 9, col: 0 })).toThrow("You can't change part of an array.")
    cmd.setCellInput(wb, s.id, 9, 5, 'x')
    expect(() => cmd.moveRange(wb, s.id, R('F10'), s.id, { row: 2, col: 0 })).toThrow("You can't change part of an array.")
    expect(wb.undoLabel).not.toBe('Move cells')
    expect(s.getValue(9, 5)).toBe('x')
    expect(s.getCell(1, 0)?.arrayRange).toEqual(R('A2:A3'))
    // moving the array down by one row overlaps itself: allowed
    cmd.moveRange(wb, s.id, R('A2:A3'), s.id, { row: 2, col: 0 })
    expect(s.getCell(3, 0)?.arrayRange).toEqual(R('A3:A4'))
    expect(label).toBeDefined()
  })

  it('copy/paste of a whole array keeps it an array at the destination', () => {
    const { wb, s } = book()
    cmd.pasteRange(wb, s.id, R('C2'), cmd.snapshotRange(wb, s.id, R('A1:A3')))
    expect(s.getCell(2, 2)?.arrayRange).toEqual(R('C3:C4'))
    expect(s.getCell(2, 2)?.formula).toBe('D3:D4*10')
    // a partial copy pastes plain formulas
    cmd.pasteRange(wb, s.id, R('F2'), cmd.snapshotRange(wb, s.id, R('A2')))
    expect(s.getCell(1, 5)?.arrayRange).toBeUndefined()
    expect(() => cmd.pasteRange(wb, s.id, R('A3'), cmd.snapshotRange(wb, s.id, R('F2')))).toThrow("You can't change part of an array.")
  })
})

describe('formatting part of a legacy array is allowed, changing its contents is not', () => {
  const REFUSED = "You can't change part of an array."
  /** The array is intact: both cells keep the formula, the range and the computed values. */
  const intact = (s: ReturnType<typeof book>['s']) => {
    for (const r of [1, 2]) {
      expect(s.getCell(r, 0)?.formula).toBe('B2:B3*10')
      expect(s.getCell(r, 0)?.arrayRange).toEqual(R('A2:A3'))
    }
    expect(s.getValue(1, 0)).toBe(10)
    expect(s.getValue(2, 0)).toBe(20)
  }
  const bold = (wb: Workbook) => wb.styles.intern({ font: { bold: true } })

  it('paste formats over one cell of an array restyles it and keeps the array', () => {
    const { wb, s } = book()
    cmd.setCellInput(wb, s.id, 9, 5, 'x')
    wb.setCellStyleId(s.id, 9, 5, bold(wb))
    cmd.pasteRange(wb, s.id, R('A3'), cmd.snapshotRange(wb, s.id, R('F10')), 'formats')
    expect(s.getCell(2, 0)?.styleId).toBe(bold(wb))
    expect(s.getCell(1, 0)?.styleId).toBeUndefined()
    intact(s)
    wb.undo()
    expect(s.getCell(2, 0)?.styleId).toBeUndefined()
    intact(s)
  })

  it('Format Painter (style ids written over part of the array) keeps the array', () => {
    const { wb, s } = book()
    // what applyPainter does for each target cell
    wb.transact('Format Painter', () => wb.setCellStyleId(s.id, 1, 0, bold(wb)))
    expect(s.getCell(1, 0)?.styleId).toBe(bold(wb))
    intact(s)
  })

  it('clear formats over part of the array keeps the array', () => {
    const { wb, s } = book()
    wb.transact('fmt', () => {
      wb.setCellStyleId(s.id, 1, 0, bold(wb))
      wb.setCellStyleId(s.id, 2, 0, bold(wb))
    })
    cmd.clearRange(wb, s.id, R('A3:A5'), 'formats')
    expect(s.getCell(2, 0)?.styleId).toBeUndefined()
    expect(s.getCell(1, 0)?.styleId).toBe(bold(wb))
    intact(s)
  })

  it('paste all, paste values, paste formulas, cut and clear contents over part of the array are refused', () => {
    const { wb, s } = book()
    cmd.setCellInput(wb, s.id, 9, 5, '7')
    const label = wb.undoLabel
    const clip = cmd.snapshotRange(wb, s.id, R('F10'))
    for (const mode of ['all', 'values', 'formulas', 'valuesAndFormats', 'noBorders'] as const)
      expect(() => cmd.pasteRange(wb, s.id, R('A3'), clip, mode), mode).toThrow(REFUSED)
    expect(() => cmd.moveRange(wb, s.id, R('A3'), s.id, { row: 9, col: 3 })).toThrow(REFUSED)
    expect(() => cmd.moveRange(wb, s.id, R('F10'), s.id, { row: 2, col: 0 })).toThrow(REFUSED)
    expect(() => cmd.clearRange(wb, s.id, R('A3:B3'), 'contents')).toThrow(REFUSED)
    expect(() => cmd.clearRange(wb, s.id, R('A1:A2'), 'all')).toThrow(REFUSED)
    // nothing changed, nothing was recorded
    expect(wb.undoLabel).toBe(label)
    expect(s.getValue(9, 5)).toBe(7)
    expect(s.getValue(2, 1)).toBe(2)
    intact(s)
    // the whole array may be cleared
    cmd.clearRange(wb, s.id, R('A1:A3'), 'contents')
    expect(s.getCell(1, 0)).toBeUndefined()
    expect(s.getCell(2, 0)).toBeUndefined()
    wb.undo()
    intact(s)
  })
})
