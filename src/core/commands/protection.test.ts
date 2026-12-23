import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { parseRange } from '../model/address'
import { book } from '../engine/testutil'
import type { Workbook } from '../model/workbook'
import { spinHash } from '../../main/crypto/spin'
import { legacyHash, newPasswordCheck, passwordProof, useSpinHash, WRONG_PASSWORD } from '../crypto/passwords'
import { MARKED_FINAL, NEEDS_PASSWORD, PROTECTED_CELL, PROTECTED_WORKBOOK, type Permission } from '../model/protection'
import type { PasswordCheck } from '../model/types'
import * as cmd from './index'
import { evaluateStart } from './evaluateSteps'
import { fillRight } from './fill'
import { findAll, replaceAll } from './findReplace'
import { goalSeek } from './goalSeek'
import { sortRange } from './sort'
import { applyAutoFilter } from './filter'
import { createTable } from './tables'
import { pasteSpecial } from './pasteSpecial'

const R = (s: string) => { const r = parseRange(s)!; return { start: r.start, end: r.end } }
const weak: PasswordCheck = { algorithm: 'SHA-512', salt: 'AAECAwQFBgcICQoLDA0ODw==', spin: 10, hash: '' }
const quick = async (pw: string): Promise<PasswordCheck> => ({ ...weak, hash: await passwordProof(weak, pw) } as PasswordCheck)

let wb: Workbook, id: string
const v = (a: string) => { const { start } = R(a); return wb.getSheet(id)!.getCell(start.row, start.col)?.value ?? null }
const f = (a: string) => { const { start } = R(a); return wb.getSheet(id)!.getCell(start.row, start.col)?.formula }
const put = (a: string, text: string) => { const { start } = R(a); cmd.setCellInput(wb, id, start.row, start.col, text) }

/** A1:C3 numbers; D1 a formula with its text hidden; B1:B3 unlocked. */
beforeEach(() => {
  const b = book()
  wb = b.wb
  id = b.sheetId
  cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [['3', '30', 'x'], ['1', '10', 'y'], ['2', '20', 'z']])
  put('D1', '=A1*2')
  cmd.formatRange(wb, id, R('B1:B3'), { protection: { locked: false } })
  cmd.formatRange(wb, id, R('D1'), { protection: { hidden: true } })
})
const protect = (...allow: Permission[]) => cmd.protectSheet(wb, id, [...cmd.DEFAULT_PERMISSIONS, ...allow])
const refused = (fn: () => unknown, text: string | RegExp = PROTECTED_CELL) => {
  const before = JSON.stringify([...wb.getSheet(id)!.cells].map(([k, c]) => [k, c.value, c.formula, c.styleId]))
  expect(fn).toThrow(text)
  expect(JSON.stringify([...wb.getSheet(id)!.cells].map(([k, c]) => [k, c.value, c.formula, c.styleId]))).toBe(before)
}

describe('sheet protection', () => {
  it('stops every way of changing a locked cell, and lets unlocked ones through', () => {
    protect()
    refused(() => put('A1', '5'))
    refused(() => put('Z99', '5'))
    refused(() => cmd.clearRange(wb, id, R('A1:B1')))
    refused(() => fillRight(wb, id, R('B1:C1')))
    refused(() => cmd.pasteRange(wb, id, R('A1'), cmd.snapshotRange(wb, id, R('B1:B2'))))
    refused(() => pasteSpecial(wb, id, R('A1'), cmd.snapshotRange(wb, id, R('B1:B2')), { what: 'values' }))
    refused(() => cmd.moveRange(wb, id, R('B1'), id, { row: 5, col: 5 }))
    refused(() => cmd.moveRange(wb, id, R('A1'), id, { row: 1, col: 1 }))
    refused(() => cmd.formatRange(wb, id, R('B1'), { font: { bold: true } }))
    refused(() => cmd.insertRows(wb, id, 0, 1))
    refused(() => cmd.deleteCols(wb, id, 1, 1))
    refused(() => cmd.setColWidths(wb, id, 0, 0, 50))
    refused(() => cmd.mergeCells(wb, id, R('B1:B2')))
    refused(() => sortRange(wb, id, R('B1:B3'), [{ col: 1 }]))
    refused(() => applyAutoFilter(wb, id, { range: R('A1:C3'), columns: {} }))
    refused(() => createTable(wb, id, R('A1:C3')))
    put('B1', '99')
    expect(v('B1')).toBe(99)
    cmd.clearRange(wb, id, R('B1:B2'))
    expect(v('B2')).toBeNull()
  })

  it('refuses the whole of a change that touches one locked cell', () => {
    protect()
    refused(() => cmd.setRangeInputs(wb, id, { row: 0, col: 1 }, [['1', '2']]))
    expect(v('B1')).toBe(30)
  })

  it('leaves undo, redo and recalculation alone', () => {
    put('A1', '4')
    protect()
    expect(v('D1')).toBe(8)
    wb.undo()
    wb.undo()
    expect(v('A1')).toBe(3)
    wb.redo()
    wb.redo()
    expect(wb.getSheet(id)!.props.protection?.enabled).toBe(true)
    cmd.unprotectSheet(wb, id)
    cmd.formatRange(wb, id, R('A1'), { protection: { locked: false } })
    protect()
    put('A1', '6')
    expect(v('D1')).toBe(12)
  })

  it('spills over locked cells, as calculation is not an edit', () => {
    cmd.formatRange(wb, id, R('F1'), { protection: { locked: false } })
    protect()
    put('F1', '=SEQUENCE(1,3)')
    expect([v('F1'), v('G1'), v('H1')]).toEqual([1, 2, 3])
  })

  it('grants what the permissions say', () => {
    protect('allowFormatCells', 'allowFormatColumns', 'allowInsertRows', 'allowDeleteRows')
    cmd.formatRange(wb, id, R('A1'), { font: { bold: true } })
    refused(() => cmd.formatRange(wb, id, R('A1'), { protection: { locked: false } }))
    refused(() => cmd.formatRange(wb, id, R('D1'), { protection: { hidden: false } }))
    cmd.setColWidths(wb, id, 0, 0, 50)
    refused(() => cmd.setRowHeights(wb, id, 0, 0, 50))
    cmd.insertRows(wb, id, 0, 2)
    expect(v('A3')).toBe(3)
    refused(() => cmd.insertCols(wb, id, 0, 1))
    refused(() => cmd.deleteRows(wb, id, 2, 1), /contains a locked cell/)
  })

  it('sorts when allowed and the cells are unlocked, filters when allowed', () => {
    applyAutoFilter(wb, id, { range: R('A1:C3'), columns: {} })
    protect('allowSort', 'allowAutoFilter')
    sortRange(wb, id, R('B1:B3'), [{ col: 1 }])
    expect([v('B1'), v('B2'), v('B3')]).toEqual([10, 20, 30])
    refused(() => sortRange(wb, id, R('A1:B3'), [{ col: 0 }]))
    applyAutoFilter(wb, id, { range: R('A1:C3'), columns: { 0: { values: ['1'] } } })
    expect([...wb.getSheet(id)!.hiddenRows]).toEqual([2])
    // The arrows may be used, not taken away.
    refused(() => applyAutoFilter(wb, id, undefined))
  })

  it('replaces only where it may', () => {
    protect()
    refused(() => replaceAll(wb, '3', '5', { within: 'sheet', sheetId: id }))
    expect(replaceAll(wb, '0', '5', { within: 'sheet', sheetId: id })).toBe(3)
    expect(v('B1')).toBe(35)
  })

  it('does not let Goal Seek write a locked cell', () => {
    protect()
    expect(() => goalSeek(wb, { sheetId: id, setCell: { row: 0, col: 3 }, target: 10, changingCell: { row: 0, col: 0 } })).toThrow(PROTECTED_CELL)
    expect(v('A1')).toBe(3)
  })

  it('opens edit ranges, those with a password after it was given', async () => {
    cmd.setEditRanges(wb, id, [{ name: 'Free', ranges: [R('A1')] }, { name: 'Pass', ranges: [R('A2')], password: await quick('test-pass') }])
    protect()
    put('A1', '7')
    refused(() => put('A2', '7'))
    const range = wb.getSheet(id)!.props.protectedRanges![1]
    expect(() => cmd.unlockEditRange(wb, id, range.id, 'nope')).toThrow(WRONG_PASSWORD)
    cmd.unlockEditRange(wb, id, range.id, await passwordProof(range.password!, 'test-pass'))
    put('A2', '7')
    expect([v('A1'), v('A2')]).toEqual([7, 7])
    refused(() => cmd.setEditRanges(wb, id, []))
  })

  it('moves edit ranges with their rows', () => {
    cmd.setEditRanges(wb, id, [{ name: 'Free', ranges: [R('A2')] }])
    cmd.insertRows(wb, id, 0, 3)
    expect(wb.getSheet(id)!.props.protectedRanges![0].ranges).toEqual([R('A5')])
  })

  it('hides formulas marked Hidden from copies and FORMULATEXT, only while protected', () => {
    put('B2', '=FORMULATEXT(D1)')
    expect(v('B2')).toBe('=A1*2')
    protect()
    put('B3', '=FORMULATEXT(D1)')
    expect(v('B3')).toMatchObject({ code: '#N/A' })
    const clip = cmd.snapshotRange(wb, id, R('D1'))
    expect(JSON.stringify(clip)).not.toContain('A1*2')
    expect(findAll(wb, 'A1*2', { within: 'sheet', sheetId: id })).toEqual([])
    expect(evaluateStart(wb, id, 0, 3)).toBeNull()
    expect(f('D1')).toBe('A1*2')
  })
})

describe('passwords', () => {
  afterEach(() => useSpinHash(null))

  it('asks for the right one', async () => {
    cmd.protectSheet(wb, id, undefined, await quick('test-pass'))
    const p = wb.getSheet(id)!.props.protection!
    expect(() => cmd.unprotectSheet(wb, id)).toThrow(NEEDS_PASSWORD)
    expect(() => wb.setSheetProp(id, 'protection', undefined)).toThrow()
    await expect(passwordProof(p.password!, 'Test-pass').then((x) => cmd.unprotectSheet(wb, id, x))).rejects.toThrow(WRONG_PASSWORD)
    cmd.unprotectSheet(wb, id, await passwordProof(p.password!, 'test-pass'))
    expect(wb.getSheet(id)!.props.protection).toBeUndefined()
  })

  it('checks the 16-bit hash of old files', () => {
    // Published values of Excel's hash.
    expect(legacyHash('password')).toBe('83AF')
    expect(legacyHash('test')).toBe('CBEB')
    cmd.protectSheet(wb, id, undefined, { legacy: 'cbeb' })
    expect(() => cmd.unprotectSheet(wb, id, legacyHash('wrong'))).toThrow(WRONG_PASSWORD)
    cmd.unprotectSheet(wb, id, legacyHash('test'))
  })

  it('makes SHA-512 checks with 100000 rounds and their own salt, and refuses algorithms it does not know', async () => {
    const slow = await passwordProof(weak, 'x')
    // As the app hashes, in its main process.
    useSpinHash(spinHash)
    expect(await passwordProof(weak, 'x')).toBe(slow)
    const a = await newPasswordCheck('x'), b = await newPasswordCheck('x')
    expect(a).toMatchObject({ algorithm: 'SHA-512', spin: 100000 })
    expect('hash' in a && 'hash' in b && a.hash !== b.hash && a.salt !== b.salt).toBe(true)
    await expect(passwordProof({ algorithm: 'WHIRLPOOL', hash: 'x' }, 'x')).rejects.toThrow(/cannot check/)
  })
})

describe('workbook protection', () => {
  it('keeps the sheets as they are', () => {
    const two = cmd.addSheet(wb, 'Two').id
    cmd.protectWorkbook(wb)
    for (const fn of [
      () => cmd.addSheet(wb), () => cmd.deleteSheet(wb, two), () => cmd.renameSheet(wb, two, 'Other'), () => cmd.duplicateSheet(wb, two),
      () => cmd.setSheetProps(wb, two, { hidden: 'hidden' } as never), () => cmd.setSheetProps(wb, two, { tabColor: '#ff0000' } as never), () => wb.transact('Move', () => wb.moveSheet(two, 0))
    ]) expect(fn).toThrow(PROTECTED_WORKBOOK)
    expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'Two'])
    put('A1', '5')
    expect(v('A1')).toBe(5)
    cmd.unprotectWorkbook(wb)
    cmd.renameSheet(wb, two, 'Other')
  })

  it('asks for its password, however it is tried', async () => {
    cmd.protectWorkbook(wb, await quick('test-pass'))
    expect(() => cmd.unprotectWorkbook(wb)).toThrow(NEEDS_PASSWORD)
    expect(() => wb.setWorkbookProps({ ...wb.props, protection: undefined })).toThrow(NEEDS_PASSWORD)
    cmd.unprotectWorkbook(wb, await passwordProof(wb.props.protection!.password!, 'test-pass'))
    cmd.addSheet(wb)
  })
})

it('a workbook marked as final takes no change until it is edited anyway', () => {
  cmd.setFinal(wb, true)
  expect(() => put('B1', '1')).toThrow(MARKED_FINAL)
  expect(() => cmd.addSheet(wb)).toThrow(MARKED_FINAL)
  wb.setSheetProp(id, 'zoom', 150)
  cmd.setFinal(wb, false)
  put('B1', '1')
  expect(v('B1')).toBe(1)
})
