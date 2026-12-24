import { describe, expect, it } from 'vitest'
import * as cmd from './index'
import { applyAutoFilter } from './filter'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { dateToSerial } from '../model/dates'
import type { CellValue } from '../model/types'
import { Workbook } from '../model/workbook'
import type { QueryTable, QueryType } from '../query'

function setup() { const wb = new Workbook(); createEngine(wb); return wb }
const T = (heads: string[], rows: CellValue[][], types: QueryType[] = []): QueryTable => ({ columns: heads.map((name, i) => ({ name, type: types[i] ?? 'any' })), rows })
const src = { kind: 'file', path: 'a.csv', content: { as: 'csv' } } as const
const grid = (wb: Workbook, id: string, ref: string) => { const r = parseRange(ref)!, s = wb.getSheet(id)!; return Array.from({ length: r.end.row - r.start.row + 1 }, (_, i) => Array.from({ length: r.end.col - r.start.col + 1 }, (_, j) => s.getValue(r.start.row + i, r.start.col + j))) }
const D = dateToSerial(2024, 2, 3)
const three = T(['Item', 'Price', 'Day'], [['a', 1, D], ['b', 2.5, D + 1], ['c', { type: 'error', code: '#VALUE!' }, null]], ['text', 'currency', 'date'])

describe('queries in the workbook', () => {
  it('load to a new sheet as a table, one undo step', () => {
    const wb = setup(), id = cmd.saveQuery(wb, { name: 'My sales: 2024', source: src, steps: [] })
    const r = cmd.loadQuery(wb, id, three, {})
    const s = wb.getSheet(r.sheetId)!, t = s.props.tables[0]
    expect([s.name, t.name, r.rows, r.errors]).toEqual(['My sales  2024', 'My_sales_2024', 3, 1])
    expect(grid(wb, s.id, 'A1:C4')).toEqual([['Item', 'Price', 'Day'], ['a', 1, D], ['b', 2.5, D + 1], ['c', null, null]])
    expect([1, 2].map((c) => wb.styles.get(s.styleIdAt(1, c)).numberFormat)).toEqual(['$#,##0.00_);($#,##0.00)', 'm/d/yyyy'])
    expect(cmd.queryTable(wb, cmd.findQuery(wb, id))?.table.id).toBe(t.id)
    wb.undo()
    expect([wb.sheets.length, cmd.findQuery(wb, id).load]).toEqual([1, {}])
    wb.redo()
    expect(cmd.queryOfTable(wb, t.id)?.id).toBe(id)
  })
  it('growing and shrinking keep the user’s columns, formats, totals and what is below', () => {
    const wb = setup(), sid = wb.sheets[0].id, s = wb.sheets[0], id = cmd.saveQuery(wb, { name: 'Q', source: src, steps: [] })
    cmd.loadQuery(wb, id, T(['Item', 'Price'], [['a', 1], ['b', 2]], ['text', 'number']), { sheetId: sid, row: 1, col: 1 })
    const tid = s.props.tables[0].id
    cmd.setCellInput(wb, sid, 1, 3, 'Double'); cmd.autoExpandTables(wb, sid, parseRange('D2')!); cmd.setCellInput(wb, sid, 2, 3, '=[@Price]*2'); cmd.autoExpandTables(wb, sid, parseRange('D3')!)
    cmd.setTableOptions(wb, tid, { totalsRow: true }); cmd.setTotalsFunction(wb, tid, 'Price', 'sum')
    cmd.formatRange(wb, sid, parseRange('C3:C4')!, { font: { bold: true } })
    cmd.setCellInput(wb, sid, 6, 1, 'below'); cmd.setCellInput(wb, sid, 0, 5, '=SUM(Q[Price])')
    expect(grid(wb, sid, 'B2:D5')).toEqual([['Item', 'Price', 'Double'], ['a', 1, 2], ['b', 2, 4], ['Total', 3, 6]])
    cmd.loadQuery(wb, id, T(['Item', 'Price'], [['a', 1], ['b', 2], ['c', 3], ['d', 4]], ['text', 'number']))
    expect(grid(wb, sid, 'B2:D9')).toEqual([['Item', 'Price', 'Double'], ['a', 1, 2], ['b', 2, 4], ['c', 3, 6], ['d', 4, 8], ['Total', 10, 20], [null, null, null], ['below', null, null]])
    expect([wb.styles.get(s.styleIdAt(5, 2)).font?.bold, s.getValue(0, 5)]).toEqual([true, 10])
    cmd.loadQuery(wb, id, T(['Item', 'Price'], [['z', 9]], ['text', 'number']))
    expect(grid(wb, sid, 'B2:D6')).toEqual([['Item', 'Price', 'Double'], ['z', 9, 18], ['Total', 9, 18], [null, null, null], ['below', null, null]])
    cmd.loadQuery(wb, id, T(['Item', 'Price'], [], ['text', 'number']))
    expect(grid(wb, sid, 'B2:D4')).toEqual([['Item', 'Price', 'Double'], [null, null, 0], ['Total', 0, 0]])
    wb.undo(); wb.undo()
    expect([s.getValue(0, 5), s.getValue(8, 1)]).toEqual([10, 'below'])
  })
  it('columns that come, go and change places', () => {
    const wb = setup(), sid = wb.sheets[0].id, s = wb.sheets[0], id = cmd.saveQuery(wb, { name: 'Q', source: src, steps: [] })
    cmd.loadQuery(wb, id, T(['A', 'B'], [[1, 2]]), { sheetId: sid })
    cmd.insertTableColumns(wb, s.props.tables[0].id, 2, 1, { names: ['Mine'] }); cmd.setCellInput(wb, sid, 1, 2, 'x')
    cmd.renameTableColumn(wb, s.props.tables[0].id, 'A', 'Alpha')
    cmd.loadQuery(wb, id, T(['C', 'A', 'a'], [[3, 1, 7]]))
    expect(grid(wb, sid, 'A1:E2')).toEqual([['Alpha', 'C', 'a', 'Mine', null], [1, 3, 7, 'x', null]])
    cmd.loadQuery(wb, id, T(['X'], [[5]]))
    expect(grid(wb, sid, 'A1:C2')).toEqual([['X', 'Mine', null], [5, 'x', null]])
  })
  it('sort and filter of the table are applied again', () => {
    const wb = setup(), sid = wb.sheets[0].id, s = wb.sheets[0], id = cmd.saveQuery(wb, { name: 'Q', source: src, steps: [] })
    cmd.loadQuery(wb, id, T(['K', 'N'], [['b', 2], ['a', 1], ['c', 3]]), { sheetId: sid, row: 0, col: 1 })
    const tid = s.props.tables[0].id
    cmd.sortList(wb, sid, { range: parseRange('B1:C4')!, header: true, keys: [{ col: 2, descending: true }], tableId: tid })
    applyAutoFilter(wb, sid, { range: parseRange('B1:C4')!, columns: { 1: { values: ['a', 'c', 'd'] } as never }, sort: [{ col: 2, descending: true }] }, 'Filter', tid)
    cmd.loadQuery(wb, id, T(['K', 'N'], [['a', 1], ['b', 2], ['c', 3], ['d', 4], ['b', 9]]))
    expect(grid(wb, sid, 'B2:C6')).toEqual([['b', 9], ['d', 4], ['c', 3], ['b', 2], ['a', 1]])
    expect([...s.hiddenRows].sort()).toEqual([1, 4])
  })
  it('refuses what does not fit, and leaves everything as it was', () => {
    const wb = setup(), sid = wb.sheets[0].id, id = cmd.saveQuery(wb, { name: 'Q', source: src, steps: [] })
    cmd.setCellInput(wb, sid, 1, 0, 'x')
    expect(() => cmd.loadQuery(wb, id, three, { sheetId: sid })).toThrow(/not empty/)
    expect(() => cmd.loadQuery(wb, id, three, { sheetId: sid, row: 1048574, col: 0 })).toThrow(/room/)
    expect(() => cmd.loadQuery(wb, id, T([], []), {})).toThrow(/no columns/)
    cmd.loadQuery(wb, id, three, { sheetId: sid, row: 0, col: 4 })
    cmd.protectSheet(wb, sid)
    expect(() => cmd.loadQuery(wb, id, three)).toThrow(/protected/i)
    expect(wb.getSheet(sid)!.props.tables).toHaveLength(1)
  })
  it('names, copies and deleting', () => {
    const wb = setup(), a = cmd.saveQuery(wb, { name: 'A b', source: src, steps: [] })
    const b = cmd.saveQuery(wb, { name: 'B', source: { kind: 'query', id: a }, steps: [] })
    cmd.saveQuery(wb, { name: 'C', source: src, steps: [], excel: { m: 'let S = #"A b", #"A b2" = Table.Foo(S, "A b", each [A b]) in #"A b2"', why: 'x' } })
    expect(() => cmd.saveQuery(wb, { name: 'a B', source: src, steps: [] })).toThrow(/already/)
    expect(() => cmd.saveQuery(wb, { name: 'v1.0', source: src, steps: [] })).toThrow(/period/)
    expect(() => cmd.deleteQuery(wb, a)).toThrow(/“B”, “C” use it/)
    cmd.saveQuery(wb, { ...cmd.findQuery(wb, a), name: 'Base' })
    expect(wb.props.queries![2].excel!.m).toBe('let S = Base, #"A b2" = Table.Foo(S, "A b", each [A b]) in #"A b2"')
    const copy = cmd.duplicateQuery(wb, b)
    expect(cmd.findQuery(wb, copy).name).toBe('B (2)')
    cmd.loadQuery(wb, b, three, {})
    const s = wb.sheets[1], dup = cmd.duplicateSheet(wb, s.id)
    expect(dup.props.tables[0].columns.some((c) => c.query)).toBe(false)
    cmd.deleteQuery(wb, b)
    expect([s.props.tables.length, s.props.tables[0].columns.some((c) => c.query), wb.props.queries!.map((q) => q.name)]).toEqual([1, false, ['Base', 'C', 'B (2)']])
    cmd.setQueryRefresh(wb, a, { refreshOnOpen: true, every: 5 })
    expect(cmd.findQuery(wb, a)).toMatchObject({ refreshOnOpen: true, every: 5 })
    cmd.setQueryRefresh(wb, a, {})
    expect(cmd.findQuery(wb, a)).not.toHaveProperty('every')
  })
  it('a hundred thousand rows are loaded and refreshed quickly', () => {
    const wb = setup(), rows = Array.from({ length: 100_000 }, (_, i): CellValue[] => [i, `name ${i}`, i / 7, D + (i % 900), i % 2 === 0])
    const id = cmd.saveQuery(wb, { name: 'Big', source: src, steps: [] }), t0 = performance.now()
    const r = cmd.loadQuery(wb, id, T(['a', 'b', 'c', 'd', 'e'], rows, ['integer', 'text', 'number', 'date', 'logical']), {})
    const t1 = performance.now()
    cmd.loadQuery(wb, id, T(['a', 'b', 'c', 'd', 'e'], rows.slice(10).map((x) => [...x]), ['integer', 'text', 'number', 'date', 'logical']))
    const t2 = performance.now()
    console.log('load', Math.round(t1 - t0), 'refresh', Math.round(t2 - t1))
    expect(wb.getSheet(r.sheetId)!.getValue(99_990, 0)).toBe(99_999)
    expect(t2 - t0).toBeLessThan(20_000)
  })
})
