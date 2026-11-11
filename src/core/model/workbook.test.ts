import { describe, expect, it } from 'vitest'
import { PartialLoadError, Workbook } from './workbook'
import { Sheet } from './sheet'
import { parseRange } from './address'
import * as cmd from '../commands'

describe('Workbook core', () => {
  it('records undo/redo for cell edits', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, '42')
    cmd.setCellInput(wb, s.id, 0, 0, 'hello')
    expect(s.getValue(0, 0)).toBe('hello')
    wb.undo()
    expect(s.getValue(0, 0)).toBe(42)
    wb.undo()
    expect(s.getValue(0, 0)).toBe(null)
    wb.redo()
    expect(s.getValue(0, 0)).toBe(42)
  })

  it('parses typed input', () => {
    expect(cmd.parseInput('1,234.5').value).toBe(1234.5)
    expect(cmd.parseInput('12%').value).toBeCloseTo(0.12)
    expect(cmd.parseInput('$5').value).toBe(5)
    expect(cmd.parseInput('=SUM(A1)').formula).toBe('SUM(A1)')
    expect(cmd.parseInput('1/1/1900').value).toBe(1)
    expect(cmd.parseInput('3/1/1900').value).toBe(61)
    expect(cmd.parseInput('TRUE').value).toBe(true)
    expect(cmd.parseInput("'007").value).toBe('007')
  })

  it('insert/delete rows shifts cells and is undoable', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a'], ['b'], ['c']])
    cmd.mergeCells(wb, s.id, parseRange('B3:C4')!)
    cmd.insertRows(wb, s.id, 1, 2)
    expect(s.getValue(0, 0)).toBe('a')
    expect(s.getValue(3, 0)).toBe('b')
    expect(s.getValue(4, 0)).toBe('c')
    expect(s.props.merges[0].start.row).toBe(4)
    cmd.deleteRows(wb, s.id, 3, 1)
    expect(s.getValue(3, 0)).toBe('c')
    wb.undo()
    wb.undo()
    expect(s.getValue(1, 0)).toBe('b')
    expect(s.props.merges[0].start.row).toBe(2)
  })

  it('formats ranges via interned styles', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.formatRange(wb, s.id, parseRange('A1:B2')!, { font: { bold: true } })
    const id = s.getCell(1, 1)!.styleId
    expect(wb.styles.get(id).font?.bold).toBe(true)
    expect(s.getCell(0, 0)!.styleId).toBe(id)
  })

  it('sorts rows', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['name', 'n'], ['b', 2], ['a', 3], ['c', 1]])
    cmd.sortRange(wb, s.id, parseRange('A1:B4')!, [{ col: 1 }], true)
    expect([1, 2, 3].map((r) => s.getValue(r, 0))).toEqual(['c', 'b', 'a'])
  })
})

describe('Workbook.historyToken (save-point tracking)', () => {
  const edit = (wb: Workbook, v: string) => cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, v)

  it('is restored exactly by undo and redo', () => {
    const wb = new Workbook()
    const t0 = wb.historyToken
    edit(wb, '1')
    const t1 = wb.historyToken
    edit(wb, '2')
    const t2 = wb.historyToken
    expect(new Set([t0, t1, t2]).size).toBe(3)
    wb.undo()
    expect(wb.historyToken).toBe(t1)
    wb.undo()
    expect(wb.historyToken).toBe(t0)
    wb.redo()
    expect(wb.historyToken).toBe(t1)
    wb.redo()
    expect(wb.historyToken).toBe(t2)
  })

  it('gives a fresh token when a new edit branches off at the same depth', () => {
    const wb = new Workbook()
    edit(wb, '1')
    const saved = wb.historyToken
    wb.undo()
    edit(wb, '9')
    expect(wb.historyToken).not.toBe(saved)
    wb.undo()
    edit(wb, '1') // same content, different branch: still a different history position
    expect(wb.historyToken).not.toBe(saved)
  })

  it('changes after withoutHistory mutations, and no history position matches the old save', () => {
    const wb = new Workbook()
    edit(wb, '1')
    const saved = wb.historyToken
    wb.withoutHistory(() => wb.setCell(wb.sheets[0].id, 5, 5, { value: 'x' }))
    expect(wb.historyToken).not.toBe(saved)
    wb.undo()
    wb.redo()
    expect(wb.historyToken).not.toBe(saved)
    const after = wb.historyToken
    wb.undo()
    wb.redo()
    expect(wb.historyToken).toBe(after)
  })

  it('is unchanged by rolled-back and no-op transactions', () => {
    const wb = new Workbook()
    edit(wb, '1')
    const saved = wb.historyToken
    expect(() => wb.transact('boom', () => { edit(wb, '2'); throw new Error('boom') })).toThrow()
    expect(wb.historyToken).toBe(saved)
    expect(() => wb.withoutHistory(() => { wb.setCell(wb.sheets[0].id, 3, 3, { value: 1 }); throw new Error('x') })).toThrow()
    expect(wb.historyToken).toBe(saved)
    edit(wb, '1') // same value: no ops, no history entry
    expect(wb.historyToken).toBe(saved)
  })

  it('stays correct when history is truncated at maxHistory', () => {
    const wb = new Workbook()
    wb.maxHistory = 3
    const tokens = [wb.historyToken]
    for (let i = 1; i <= 5; i++) {
      edit(wb, String(i))
      tokens.push(wb.historyToken)
    }
    // Only 3 undo steps remain: undoing them all lands on the state after edit 2.
    while (wb.undo());
    expect(wb.historyToken).toBe(tokens[2])
    expect(wb.sheets[0].getValue(0, 0)).toBe(2)
    while (wb.redo());
    expect(wb.historyToken).toBe(tokens[5])
  })

  it('survives clearHistory without changing the current token', () => {
    const wb = new Workbook()
    edit(wb, '1')
    const saved = wb.historyToken
    wb.clearHistory()
    expect(wb.historyToken).toBe(saved)
    edit(wb, '2')
    expect(wb.historyToken).not.toBe(saved)
  })
})

describe('dates', () => {
  it('serial 0 is the fictitious 1/0/1900 (Saturday), times on day 0 keep their clock', async () => {
    const { serialToParts } = await import('./dates')
    expect(serialToParts(0)).toMatchObject({ year: 1900, month: 1, day: 0, weekday: 6, hour: 0 })
    expect(serialToParts(0.5)).toMatchObject({ year: 1900, month: 1, day: 0, hour: 12 })
    expect(serialToParts(1)).toMatchObject({ year: 1900, month: 1, day: 1, weekday: 0 }) // Excel: WEEKDAY(1) = 1 (Sunday)
    expect(serialToParts(60).weekday).toBe(3)
    expect(serialToParts(61).weekday).toBe(4)
    expect(serialToParts(45292).weekday).toBe(1) // 2024-01-01 was a Monday
    expect(serialToParts(60)).toMatchObject({ year: 1900, month: 2, day: 29 })
    expect(serialToParts(61)).toMatchObject({ year: 1900, month: 3, day: 1 })
  })
})

describe('bounded-rollback loads', () => {
  it('withoutHistory always rolls back, however many ops', () => {
    const wb = new Workbook()
    const id = wb.sheets[0].id
    const cap = Workbook.HISTORYLESS_OP_CAP
    Workbook.HISTORYLESS_OP_CAP = 5
    try {
      expect(() => wb.withoutHistory(() => { for (let i = 0; i < 20; i++) wb.setCell(id, i, 0, { value: i }); throw new Error('x') })).toThrow('x')
      expect(wb.sheets[0].cells.size).toBe(0)
    } finally {
      Workbook.HISTORYLESS_OP_CAP = cap
    }
  })
  it('loadWithoutRollback drops ops past the cap and reports a failed load explicitly', () => {
    const wb = new Workbook({ empty: true })
    const cap = Workbook.HISTORYLESS_OP_CAP
    Workbook.HISTORYLESS_OP_CAP = 5
    try {
      const s = new Sheet('s1', 'Sheet1')
      expect(() => wb.loadWithoutRollback(() => { wb.insertSheet(s); for (let i = 0; i < 20; i++) wb.setCell('s1', i, 0, { value: i }); throw new Error('bad file') })).toThrow(PartialLoadError)
      // under the cap it still rolls back fully
      const wb2 = new Workbook({ empty: true })
      expect(() => wb2.loadWithoutRollback(() => { wb2.insertSheet(new Sheet('s2', 'S')); throw new Error('early') })).toThrow('early')
      expect(wb2.sheets).toHaveLength(0)
    } finally {
      Workbook.HISTORYLESS_OP_CAP = cap
    }
  })
  it('refuses documents with history', () => {
    const wb = new Workbook()
    wb.setCell(wb.sheets[0].id, 0, 0, { value: 1 })
    expect(() => wb.loadWithoutRollback(() => 1)).toThrow(/fresh workbooks/)
  })
})
