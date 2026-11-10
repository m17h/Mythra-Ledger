import { describe, expect, it } from 'vitest'
import { Workbook } from './workbook'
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
