import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { book } from '../engine/testutil'
import { parseAddress } from '../model/address'

const A = (a: string) => parseAddress(a)!

/** The two sheets of scripts/excel/make-whatif.ps1. */
function two() {
  const b = book({ A1: 'old' })
  cmd.addSheet(b.wb, 'East'); cmd.addSheet(b.wb, 'West')
  const id = (n: string) => b.wb.getSheetByName(n)!.id
  cmd.setRangeInputs(b.wb, id('East'), A('A1'), [['Item', 'Q1', 'Q2'], ['Pear', 1, 2], ['Apple', 3, 4]])
  cmd.setRangeInputs(b.wb, id('West'), A('A1'), [['Item', 'Q2', 'Q1'], ['Apple', 10, 20], ['Fig', 30, 40]])
  const rows = (r1: number, r2: number, cols: number) => Array.from({ length: r2 - r1 + 1 }, (_, i) => Array.from({ length: cols }, (_, j) => b.wb.getSheet(b.sheetId)!.getValue(r1 + i, j)))
  return { ...b, rows }
}
const refs = ['East!$A$1:$C$3', 'West!$A$1:$C$3']

describe('consolidate', () => {
  it('matches labels, as Excel', () => {
    const b = two()
    const r = cmd.consolidate(b.wb, b.sheetId, A('A3'), { fn: 'average', refs, topLabels: true, leftLabels: true })
    expect(r).toEqual({ start: A('A3'), end: A('C6') })
    expect(b.rows(2, 5, 3)).toEqual([[null, 'Q1', 'Q2'], ['Pear', 1, 2], ['Apple', 11.5, 7], ['Fig', 40, 30]])
    b.wb.undo()
    expect(b.rows(2, 5, 3).flat().every((v) => v === null)).toBe(true)
  })

  it('links to the sources with an outline', () => {
    const b = two()
    cmd.consolidate(b.wb, b.sheetId, A('A3'), { fn: 'sum', refs, topLabels: true, leftLabels: true, link: true })
    const s = b.wb.getSheet(b.sheetId)!
    expect(b.rows(2, 9, 4)).toEqual([[null, null, 'Q1', 'Q2'], [null, 'East', 1, 2], ['Pear', null, 1, 2], [null, 'East', 3, 4], [null, 'West', 20, 10], ['Apple', null, 23, 14], [null, 'West', 40, 30], ['Fig', null, 40, 30]])
    expect(s.getCell(3, 2)?.formula).toBe('East!$B$2')
    expect(s.getCell(7, 2)?.formula).toBe('SUM(C6:C7)')
    expect([...s.hiddenRows].sort()).toEqual([3, 5, 6, 8])
    b.set('West!C2', 100)
    expect(b.get('Sheet1!C8')).toBe(103)
    b.wb.undo(); b.wb.undo()
    expect(s.props.rowGroups).toEqual([])
    expect(s.hiddenRows.size).toBe(0)
  })

  it('by position, every function', () => {
    const b = two(), pos = ['East!B2:C3', 'West!B2:C3']
    const f = (fn: string) => { cmd.consolidate(b.wb, b.sheetId, A('A1'), { fn, refs: pos }); return b.rows(0, 1, 2).flat() }
    expect(f('sum')).toEqual([11, 22, 33, 44])
    expect(f('count')).toEqual([2, 2, 2, 2])
    expect(f('max')).toEqual([10, 20, 30, 40])
    expect(f('min')).toEqual([1, 2, 3, 4])
    expect(f('product')).toEqual([10, 40, 90, 160])
    expect(f('var')).toEqual([40.5, 162, 364.5, 648])
    expect(f('varp')).toEqual([20.25, 81, 182.25, 324])
    b.set('West!B2', '=1/0'); b.set('East!C2', 'text')
    expect(f('sum')).toMatchObject([{ code: '#DIV/0!' }, 20, 33, 44])
    expect(f('countNums')).toMatchObject([{ code: '#DIV/0!' }, 1, 2, 2])
    expect(f('stdDev')[1]).toMatchObject({ code: '#DIV/0!' })
  })

  it('refuses what cannot be', () => {
    const b = two(), go = (o: Partial<cmd.ConsolidateOptions>, at = 'A1') => () => cmd.consolidate(b.wb, b.sheetId, A(at), { fn: 'sum', refs, ...o })
    expect(go({ refs: [] })).toThrow(/at least one/)
    expect(go({ refs: ['nix!'] })).toThrow(/not a valid reference/)
    expect(go({ fn: 'x' })).toThrow(/function/)
    expect(go({ refs: ['Sheet1!A1:B2'] })).toThrow(/overlap/)
    expect(go({ refs: ['Sheet1!A1:B2'], link: true }, 'F1')).toThrow(/another sheet/)
    expect(go({ refs: ['East!A1'], topLabels: true })).toThrow(/too small/)
  })
})
