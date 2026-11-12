/**
 * Content edits to part of a legacy (CSE) array are refused with Excel's "You can't change part of
 * an array." (typing, clearing, filling, Ctrl+Enter, Replace All), before anything changes. Editing
 * the anchor (top-left) cell or the whole array is allowed; formatting part of an array is allowed.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { parseRange } from '../model/address'
import { createEngine } from '../engine'
import * as cmd from '.'
import { autoFill, fillDown, fillSelectionInput } from './fill'
import { replaceAll } from './findReplace'

const R = (a: string) => parseRange(a)!
const REFUSED = "You can't change part of an array."

/** A2:A3 = {=B2:B3*10} as a legacy (CSE) array, B2:B3 = 1, 2. */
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

/** Formula, value and array range of A1:A4, plus the undo label. */
function snap(wb: Workbook) {
  const s = wb.sheets[0]
  const cells = [0, 1, 2, 3].map((r) => {
    const c = s.getCell(r, 0)
    return c ? { f: c.formula, v: c.value, ar: c.arrayRange } : null
  })
  return { cells, undo: wb.canUndo ? wb.undoLabel : null }
}

function refused(wb: Workbook, edit: () => void): void {
  const before = snap(wb)
  expect(edit).toThrow(REFUSED)
  expect(snap(wb)).toEqual(before)
}

describe('content edits to part of a legacy array are refused', () => {
  it('typing into a member other than the anchor', () => {
    const { wb, s } = book()
    refused(wb, () => cmd.setCellInput(wb, s.id, 2, 0, '=LEN(COLUMN())'))
    refused(wb, () => cmd.setCellInput(wb, s.id, 2, 0, ''))
    refused(wb, () => cmd.setRangeInputs(wb, s.id, { row: 2, col: 0 }, [[5]]))
    // a block covering only part of the array
    refused(wb, () => cmd.setRangeInputs(wb, s.id, { row: 2, col: 0 }, [[5], [6]]))
    expect(s.getValue(2, 0)).toBe(20)
  })

  it('clearing the contents of part (formats of part are fine)', () => {
    const { wb, s } = book()
    refused(wb, () => cmd.clearRange(wb, s.id, R('A3:A4')))
    refused(wb, () => cmd.clearRange(wb, s.id, R('A3'), 'all'))
    cmd.clearRange(wb, s.id, R('A3'), 'formats')
    expect(s.getCell(2, 0)?.arrayRange).toEqual(R('A2:A3'))
  })

  it('filling into part, or shrinking a fill over part', () => {
    const { wb, s } = book()
    cmd.setCellInput(wb, s.id, 0, 0, '7')
    refused(wb, () => fillDown(wb, s.id, R('A1:A2')))
    refused(wb, () => autoFill(wb, s.id, R('A1'), R('A1:A2')))
    refused(wb, () => autoFill(wb, s.id, R('A1:A2'), R('A1')))
    refused(wb, () => fillSelectionInput(wb, s.id, [R('A3:A4')], { row: 2, col: 0 }, '9'))
    refused(wb, () => fillSelectionInput(wb, s.id, [R('A3')], { row: 2, col: 0 }, '9'))
    // formats only: allowed
    autoFill(wb, s.id, R('A1'), R('A1:A2'), { what: 'formats' })
    expect(s.getCell(1, 0)?.arrayRange).toEqual(R('A2:A3'))
  })

  it('Replace All over a member changes nothing', () => {
    const { wb, s } = book()
    refused(wb, () => replaceAll(wb, 'B3', 'B4', { within: 'sheet', sheetId: s.id }))
  })
})

describe('editing the whole array is allowed', () => {
  it('typing into the anchor of a multi-cell array is refused (as in Excel), with no change', () => {
    const { wb, s } = book()
    const before = wb.historyToken
    expect(() => cmd.setCellInput(wb, s.id, 1, 0, '5')).toThrow("You can't change part of an array.")
    expect(wb.historyToken).toBe(before)
    expect(s.getCell(1, 0)?.arrayRange).toEqual(R('A2:A3'))
    expect(s.getValue(2, 0)).toBe(20)
  })

  it('writing, clearing or filling the whole array', () => {
    const { wb, s } = book()
    cmd.setRangeInputs(wb, s.id, { row: 1, col: 0 }, [[1], [2]])
    expect([s.getValue(1, 0), s.getValue(2, 0)]).toEqual([1, 2])
    expect(s.getCell(2, 0)?.arrayRange).toBeUndefined()
    wb.undo()
    cmd.clearRange(wb, s.id, R('A2:A3'))
    expect(s.getCell(2, 0)).toBeUndefined()
    wb.undo()
    cmd.setCellInput(wb, s.id, 0, 0, '7')
    fillDown(wb, s.id, R('A1:A3'))
    expect([s.getValue(1, 0), s.getValue(2, 0)]).toEqual([7, 7])
    fillSelectionInput(wb, s.id, [R('A2:A3')], { row: 1, col: 0 }, '3')
    expect([s.getValue(1, 0), s.getValue(2, 0)]).toEqual([3, 3])
  })
})

describe('merging over part of a legacy array is refused (merge clears all but the top-left cell)', () => {
  // Seeds 100281 / 103096 (long differential tier): merging D9:F10 over the anchor of {D10:D11}
  // cleared the anchor and left an orphaned member, so the engine's incremental state and its
  // rebuild disagreed after the next band edit.
  it('a merge clearing some members, or keeping one as its top-left, is refused before anything changes', () => {
    const { wb, s } = book()
    refused(wb, () => cmd.mergeCells(wb, s.id, R('A1:C2')))
    refused(wb, () => cmd.mergeCells(wb, s.id, R('A2:B3'))) // A2 kept, A3 cleared
    expect(s.props.merges).toEqual([])
    expect([s.getValue(1, 0), s.getValue(2, 0)]).toEqual([10, 20])
  })
  it('a merge clearing the whole array, or touching no member, is allowed', () => {
    const { wb, s } = book()
    cmd.mergeCells(wb, s.id, R('A4:C5'))
    expect(s.props.merges.length).toBe(1)
    cmd.mergeCells(wb, s.id, R('A1:A3')) // A1 kept; both members cleared
    expect(s.getCell(1, 0)?.arrayRange).toBeUndefined()
    expect(s.getCell(2, 0)?.arrayRange).toBeUndefined()
    wb.undo()
    expect([s.getValue(1, 0), s.getValue(2, 0)]).toEqual([10, 20])
  })
})
