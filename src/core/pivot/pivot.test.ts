import { describe, expect, it } from 'vitest'
import { computePivot, aggregate, pivotItemLabel, pivotLookup, type PivotSource } from './compute'
import type { PivotDef } from './types'
import { book } from '../engine/testutil'
import * as cmd from '../commands'
import { parseRange } from '../model/address'

const src: PivotSource = {
  headers: ['Region', 'Product', 'Qtr', 'Sales'],
  rows: [
    ['East', 'Apple', 'Q1', 10],
    ['West', 'Apple', 'Q1', 20],
    ['East', 'Pear', 'Q2', 5],
    ['West', 'Pear', 'Q1', 15],
    ['east', 'Apple', 'Q2', 1],
    [null, 'Pear', 'Q2', 4]
  ]
}

const base = (p: Partial<PivotDef>): PivotDef => ({
  id: 'p1', name: 'PivotTable1', source: { sheetId: 's', range: parseRange('A1:D7')! }, location: { row: 0, col: 0 },
  rows: [], cols: [], values: [], filters: [], ...p
})

describe('pivot aggregation', () => {
  it('implements every summary function', () => {
    const xs = [1, 2, 3, 'x', null, 4]
    expect(aggregate(xs, 'sum')).toBe(10)
    expect(aggregate(xs, 'count')).toBe(5)
    expect(aggregate(xs, 'countNumbers')).toBe(4)
    expect(aggregate(xs, 'average')).toBe(2.5)
    expect(aggregate(xs, 'max')).toBe(4)
    expect(aggregate(xs, 'min')).toBe(1)
    expect(aggregate(xs, 'product')).toBe(24)
    expect(aggregate(xs, 'var') as number).toBeCloseTo(1.6666667, 6)
    expect(aggregate(xs, 'varp')).toBe(1.25)
    expect(aggregate(xs, 'stdev') as number).toBeCloseTo(Math.sqrt(5 / 3), 10)
    expect(aggregate(xs, 'stdevp') as number).toBeCloseTo(Math.sqrt(1.25), 10)
    expect(aggregate(['a'], 'average')).toEqual({ type: 'error', code: '#DIV/0!' })
    expect(aggregate([1], 'stdev')).toEqual({ type: 'error', code: '#DIV/0!' })
  })
  it('labels items like Excel', () => {
    expect(pivotItemLabel(null)).toBe('(blank)')
    expect(pivotItemLabel(true)).toBe('TRUE')
    expect(pivotItemLabel(0.1 + 0.2)).toBe('0.3')
  })
})

describe('computePivot', () => {
  it('builds a compact report with grand total (items grouped case-insensitively, blanks last)', () => {
    const r = computePivot(base({ rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(r.cells).toEqual([
      ['Row Labels', 'Sum of Sales'],
      ['East', 16],
      ['West', 35],
      ['(blank)', 4],
      ['Grand Total', 55]
    ])
    expect(r.info[0][0]?.role).toBe('header')
    expect(r.info[4][1]?.role).toBe('grand')
    expect(r.items.Region).toEqual(['East', 'West', '(blank)'])
  })

  it('cross-tabulates with column labels and totals', () => {
    const r = computePivot(base({ rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(r.cells).toEqual([
      ['Sum of Sales', 'Column Labels', null, null],
      ['Row Labels', 'Apple', 'Pear', 'Grand Total'],
      ['East', 11, 5, 16],
      ['West', 20, 15, 35],
      ['(blank)', null, 4, 4],
      ['Grand Total', 31, 24, 55]
    ])
    expect(r.bodyRow).toBe(2)
  })

  it('nests row fields with subtotals on the group row (compact) and indents children', () => {
    const r = computePivot(base({ rows: [{ field: 'Region' }, { field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(r.cells.slice(0, 4)).toEqual([['Row Labels', 'Sum of Sales'], ['East', 16], ['Apple', 11], ['Pear', 5]])
    expect(r.info[1][0]?.role).toBe('subtotalLabel')
    expect(r.info[2][0]?.indent).toBe(1)
  })

  it('tabular form puts each row field in its own column with "X Total" rows', () => {
    const r = computePivot(base({ layout: 'tabular', rows: [{ field: 'Region' }, { field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }], rowGrandTotals: true }), src)
    expect(r.cells.slice(0, 5)).toEqual([
      ['Region', 'Product', 'Sum of Sales'],
      ['East', 'Apple', 11],
      [null, 'Pear', 5],
      ['East Total', null, 16],
      ['West', 'Apple', 20]
    ])
  })

  it('supports several value fields, aggregations and number formats', () => {
    const r = computePivot(base({ rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }, { field: 'Sales', agg: 'average', numberFormat: '0.0' }, { field: 'Product', agg: 'count' }] }), src)
    expect(r.cells[0]).toEqual(['Row Labels', 'Sum of Sales', 'Average of Sales', 'Count of Product'])
    expect(r.cells[1]).toEqual(['East', 16, 16 / 3, 3])
    expect(r.info[1][2]?.numberFormat).toBe('0.0')
  })

  it('shows values as % of grand / row / column totals', () => {
    const def = (showAs: 'percentOfGrandTotal' | 'percentOfRowTotal' | 'percentOfColumnTotal') =>
      computePivot(base({ rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [{ field: 'Sales', agg: 'sum', showAs }] }), src)
    const g = def('percentOfGrandTotal')
    expect(g.cells[2][1] as number).toBeCloseTo(11 / 55, 12)
    expect(g.cells[5][3]).toBe(1)
    expect(g.info[2][1]?.numberFormat).toBe('0.00%')
    const row = def('percentOfRowTotal')
    expect(row.cells[2][1] as number).toBeCloseTo(11 / 16, 12)
    expect(row.cells[2][3]).toBe(1)
    const col = def('percentOfColumnTotal')
    expect(col.cells[2][1] as number).toBeCloseTo(11 / 31, 12)
    expect(col.cells[5][1]).toBe(1)
  })

  it('applies report filters, hidden items and sorting', () => {
    const f = computePivot(base({ rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }], filters: [{ field: 'Qtr', selected: ['Q1'] }] }), src)
    expect(f.cells).toEqual([
      ['Qtr', 'Q1'],
      [null, null],
      ['Row Labels', 'Sum of Sales'],
      ['East', 10],
      ['West', 35],
      ['Grand Total', 45]
    ])
    expect(f.info[0][0]?.role).toBe('filterLabel')
    const h = computePivot(base({ rows: [{ field: 'Region', hidden: ['(blank)', 'west'] }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(h.cells.slice(1)).toEqual([['East', 16], ['Grand Total', 16]])
    const s = computePivot(base({ rows: [{ field: 'Region', sortByValue: { value: 0, order: 'desc' } }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(s.cells.slice(1, 4).map((r) => r[0])).toEqual(['West', 'East', '(blank)'])
    const d = computePivot(base({ rows: [{ field: 'Region', sort: 'desc' }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(d.cells[1][0]).toBe('(blank)')
  })

  it('turns grand totals and subtotals off', () => {
    const r = computePivot(base({ rows: [{ field: 'Region' }, { field: 'Product' }], cols: [{ field: 'Qtr' }], values: [{ field: 'Sales', agg: 'sum' }], rowGrandTotals: false, colGrandTotals: false, subtotals: 'none' }), src)
    expect(r.cells[1]).toEqual(['Row Labels', 'Q1', 'Q2'])
    expect(r.cells[2]).toEqual(['East', null, null])
    expect(r.cells[r.cells.length - 1][0]).not.toBe('Grand Total')
  })

  it('a values-only report has no label column', () => {
    const r = computePivot(base({ values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(r.cells).toEqual([['Sum of Sales'], [55]])
  })

  it('rejects unknown fields', () => {
    expect(() => computePivot(base({ rows: [{ field: 'Nope' }] }), src)).toThrow(/not in the PivotTable source/)
  })

  it('looks up value cells of the report for GETPIVOTDATA', () => {
    const d = base({ rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] })
    const r = computePivot(d, src)
    const def = { ...d, cellIndex: r.index }
    const at = (hit: [number, number] | null) => (hit ? r.cells[hit[0]][hit[1]] : null)
    expect(at(pivotLookup(def, 'Sum of Sales', []))).toBe(55)
    expect(at(pivotLookup(def, 'Sales', [['Region', 'East'], ['Product', 'Apple']]))).toBe(11)
    expect(at(pivotLookup(def, 'Sales', [['Region', '(blank)']]))).toBe(4)
    expect(pivotLookup(def, 'Sales', [['Region', 'North']])).toBeNull()
    expect(pivotLookup(def, 'Sales', [['Qtr', 'Q1']])).toBeNull()
  })

  it('groups items by typed, lossless keys (labels are display only)', () => {
    const s: PivotSource = { headers: ['K', 'V'], rows: [[0, 1], [1e-13, 2], [1, 4], ['1', 8], [null, 16], ['(blank)', 32]] }
    const r = computePivot(base({ rows: [{ field: 'K' }], values: [{ field: 'V', agg: 'sum' }] }), s)
    // numbers, then text ("(blank)" text sorts before "1"), then the real blank last
    expect(r.cells.slice(1, -1).map((x) => x[1])).toEqual([1, 2, 4, 32, 8, 16])
    expect(r.cells[2][0]).toBe(1e-13)
  })

  it('honours per-field subtotals in compact form', () => {
    const r = computePivot(base({ rows: [{ field: 'Region', subtotals: false }, { field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] }), src)
    expect(r.cells[1]).toEqual(['East', null])
    expect(r.cells[2]).toEqual(['Apple', 11])
    expect(r.info[1][1]?.role).not.toBe('subtotal')
  })

  it('computes large reports without per-cell denominator rescans or spread overflow', () => {
    const rows: (string | number)[][] = []
    for (let i = 0; i < 160_000; i++) rows.push([`r${i % 400}`, `c${i % 20}`, i % 97])
    const s: PivotSource = { headers: ['R', 'C', 'V'], rows }
    const t0 = performance.now()
    const r = computePivot(base({ rows: [{ field: 'R' }], cols: [{ field: 'C' }], values: [{ field: 'V', agg: 'max' }, { field: 'V', agg: 'sum', showAs: 'percentOfGrandTotal' }] }), s)
    expect(performance.now() - t0).toBeLessThan(4000)
    expect(r.cells[r.cells.length - 1][r.cols - 2]).toBe(96)
    expect(aggregate(rows.map((x) => x[2] as number), 'max')).toBe(96)
    expect(aggregate(rows.map((x) => x[2] as number), 'min')).toBe(0)
  })
})

describe('pivot commands', () => {
  const data = (): Record<string, string | number> => ({
    A1: 'Region', B1: 'Product', C1: 'Sales',
    A2: 'East', B2: 'Apple', C2: 10,
    A3: 'West', B3: 'Apple', C3: 20,
    A4: 'East', B4: 'Pear', C4: 5
  })

  it('creates a pivot on a new sheet as one undo step, styled like Excel', () => {
    const t = book(data())
    const { sheetId, pivot } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:C4')! }, newSheet: true, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] })
    const s = t.wb.getSheet(sheetId)!
    expect(t.wb.sheets.length).toBe(2)
    expect(t.wb.sheets[0].id).toBe(sheetId) // inserted before the source sheet, like Excel
    expect(pivot.name).toBe('PivotTable1')
    expect(pivot.output).toEqual(parseRange('A3:B6'))
    expect(s.getValue(2, 0)).toBe('Row Labels')
    expect(s.getValue(3, 0)).toBe('East')
    expect(s.getValue(3, 1)).toBe(15)
    expect(s.getValue(5, 1)).toBe(35)
    expect(t.wb.styles.get(s.getCell(2, 0)!.styleId).font?.bold).toBe(true)
    expect(t.wb.styles.get(s.getCell(5, 0)!.styleId).font?.bold).toBe(true)
    expect(cmd.pivotAt(t.wb, sheetId, 4, 1)?.id).toBe(pivot.id)
    expect(cmd.pivotAt(t.wb, sheetId, 9, 9)).toBeNull()
    t.wb.undo()
    expect(t.wb.sheets.length).toBe(1)
  })

  it('updates, refreshes after source edits and deletes', () => {
    const t = book(data())
    const { sheetId, pivot } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:C4')! }, sheetId: t.sheetId, location: { row: 0, col: 5 }, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] })
    const s = t.wb.getSheet(sheetId)!
    expect(s.getValue(1, 6)).toBe(15)
    cmd.updatePivot(t.wb, sheetId, pivot.id, { cols: [{ field: 'Product' }] })
    expect(s.getValue(1, 6)).toBe('Apple')
    expect(s.getValue(2, 6)).toBe(10)
    t.wb.undo()
    expect(s.getValue(1, 6)).toBe(15)
    expect(s.getValue(1, 7)).toBeNull()
    t.set('C2', 100)
    expect(s.getValue(1, 6)).toBe(15) // not refreshed until asked
    cmd.refreshPivot(t.wb, sheetId, pivot.id)
    expect(s.getValue(1, 6)).toBe(105)
    t.set('C3', 1)
    expect(cmd.refreshAllPivots(t.wb)).toEqual({})
    expect(s.getValue(2, 6)).toBe(1)
    cmd.deletePivot(t.wb, sheetId, pivot.id)
    expect(s.getValue(1, 6)).toBeNull()
    expect(s.props.pivots).toEqual([])
  })

  it('refuses to overwrite data unless forced and reports conflicts', () => {
    const t = book({ ...data(), F2: 'keep' })
    const input = { source: { sheetId: t.sheetId, range: parseRange('A1:C4')! }, sheetId: t.sheetId, location: { row: 0, col: 5 }, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' as const }] }
    expect(() => cmd.createPivot(t.wb, input)).toThrow(/already data/)
    expect(t.get('F2')).toBe('keep')
    cmd.createPivot(t.wb, { ...input, force: true })
    expect(t.get('F2')).toBe('East')
  })

  it('rejects sources without headers', () => {
    const t = book({ A1: 'x', A2: 1, B2: 2 })
    expect(() => cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:B2')! }, newSheet: true })).toThrow(/field name is not valid/)
    expect(t.wb.sheets.length).toBe(1)
  })

  it('follows inserted rows in the source and moves with its sheet', () => {
    const t = book(data())
    const { sheetId, pivot } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:C4')! }, sheetId: t.sheetId, location: { row: 0, col: 5 }, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] })
    cmd.insertRows(t.wb, t.sheetId, 2, 1)
    const p = cmd.findPivot(t.wb, pivot.id)!.pivot
    expect(p.source.range).toEqual(parseRange('A1:C5'))
    expect(p.location).toEqual({ row: 0, col: 5 })
    cmd.insertRows(t.wb, t.sheetId, 0, 2)
    const q = cmd.findPivot(t.wb, pivot.id)!.pivot
    expect(q.location).toEqual({ row: 2, col: 5 })
    expect(q.output?.start).toEqual({ row: 2, col: 5 })
    void sheetId
  })

  it('whole-column sources stop at the data', () => {
    const t = book(data())
    const { pivot } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A:C')! }, newSheet: true, rows: [{ field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] })
    expect(pivot.output).toEqual(parseRange('A3:B6'))
  })
})

describe('GETPIVOTDATA', () => {
  it('reads the refreshed report (not live source), honouring hidden items and Show Values As', () => {
    const t = book({ A1: 'Region', B1: 'Product', C1: 'Sales', A2: 'East', B2: 'Apple', C2: 10, A3: 'West', B3: 'Apple', C3: 20, A4: 'East', B4: 'Pear', C4: 5 })
    cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:C4')! }, sheetId: t.sheetId, location: { row: 0, col: 5 }, rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] })
    t.set('J1', '=GETPIVOTDATA("Sum of Sales",$F$1)')
    t.set('J2', '=GETPIVOTDATA("Sales",F1,"Region","East","Product","Pear")')
    t.set('J3', '=GETPIVOTDATA("Sales",F1,"Region","North")')
    t.set('J4', '=GETPIVOTDATA("Sales",A1)')
    expect(t.get('J1')).toBe(35)
    expect(t.get('J2')).toBe(5)
    expect(t.get('J3')).toEqual({ type: 'error', code: '#REF!' })
    expect(t.get('J4')).toEqual({ type: 'error', code: '#REF!' })
    t.set('C4', 7)
    expect(t.get('J2')).toBe(5) // like Excel: the report is not refreshed yet
    const id = t.wb.sheets[0].props.pivots![0].id
    cmd.refreshPivot(t.wb, t.sheetId, id)
    expect(t.get('J2')).toBe(7)
    cmd.updatePivot(t.wb, t.sheetId, id, { rows: [{ field: 'Region', hidden: ['West'] }], values: [{ field: 'Sales', agg: 'sum', showAs: 'percentOfGrandTotal' }] })
    t.set('J5', '=GETPIVOTDATA("Sales",F1,"Region","West")')
    t.set('J6', '=GETPIVOTDATA("Sales",F1,"Region","East","Product","Pear")')
    expect(t.get('J5')).toEqual({ type: 'error', code: '#REF!' })
    expect(t.get('J6') as number).toBeCloseTo(7 / 17, 12)
  })
})

describe('pivot refresh safety, undo and structure', () => {
  const data = (): Record<string, string | number> => ({ A1: 'Region', B1: 'Sales', A2: 'East', B2: 10, A3: 'West', B3: 20 })
  const make = (extra: Record<string, string | number> = {}) => {
    const t = book({ ...data(), ...extra })
    const { pivot } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:B9')! }, sheetId: t.sheetId, location: { row: 0, col: 4 }, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] })
    return { t, id: pivot.id }
  }

  it('refresh never silently overwrites cells the report grows into', () => {
    const { t, id } = make({ E6: 'keep me' })
    t.set('A4', 'North')
    t.set('B4', 5)
    t.set('A5', 'South')
    t.set('B5', 1)
    expect(cmd.refreshConflicts(t.wb).map((c) => c.pivot.id)).toEqual([id])
    expect(() => cmd.refreshPivot(t.wb, t.sheetId, id)).toThrow(cmd.PivotConflictError)
    expect(t.get('E6')).toBe('keep me')
    expect(cmd.refreshAllPivots(t.wb)).toHaveProperty('PivotTable1')
    expect(t.get('E6')).toBe('keep me')
    cmd.refreshPivot(t.wb, t.sheetId, id, { force: true })
    expect(t.get('E6')).toBe('Grand Total')
  })

  it('auto-refresh joins the source edit’s undo step and never overwrites data', () => {
    const { t, id } = make({ E6: 'keep' })
    t.set('B2', 100)
    const problems = cmd.autoRefreshPivots(t.wb, t.wb.historyToken, [{ sheetId: t.sheetId, id }])
    expect(problems).toEqual({})
    expect(t.get('F2')).toBe(100)
    t.wb.undo() // one step: both the edit and the refresh
    expect(t.get('B2')).toBe(10)
    expect(t.get('F2')).toBe(10)
    t.wb.redo()
    expect(t.get('F2')).toBe(100)
    t.set('A4', 'North')
    t.set('B4', 1)
    t.set('A5', 'South')
    t.set('B5', 1)
    const p2 = cmd.autoRefreshPivots(t.wb, t.wb.historyToken, [{ sheetId: t.sheetId, id }])
    expect(p2.PivotTable1).toMatch(/already data/)
    expect(t.get('E6')).toBe('keep')
  })

  it('a stale token makes the refresh its own step', () => {
    const { t, id } = make()
    const token = t.wb.historyToken
    t.set('B2', 50)
    cmd.autoRefreshPivots(t.wb, token, [{ sheetId: t.sheetId, id }])
    t.wb.undo()
    expect(t.get('B2')).toBe(50)
  })

  it('cut/move of the source updates the pivot; deleting it gives a clear refresh error', () => {
    const { t, id } = make()
    cmd.moveRange(t.wb, t.sheetId, parseRange('A1:B9')!, t.sheetId, { row: 20, col: 0 })
    expect(cmd.findPivot(t.wb, id)!.pivot.source.range).toEqual(parseRange('A21:B29'))
    cmd.refreshPivot(t.wb, t.sheetId, id)
    expect(t.get('F3')).toBe(20)
    cmd.deleteRows(t.wb, t.sheetId, 20, 9)
    expect(cmd.findPivot(t.wb, id)!.pivot.source.broken).toBe(true)
    expect(() => cmd.refreshPivot(t.wb, t.sheetId, id)).toThrow(/Reference isn’t valid/)
    const u = book({ ...data() }, ['Report'])
    const made = cmd.createPivot(u.wb, { source: { sheetId: u.sheetId, range: parseRange('A1:B3')! }, sheetId: u.sheet('Report'), location: { row: 0, col: 0 }, rows: [{ field: 'Region' }] })
    cmd.deleteSheet(u.wb, u.sheetId)
    expect(() => cmd.refreshPivot(u.wb, made.sheetId, made.pivot.id)).toThrow(/Reference isn’t valid/)
  })

  it('duplicating a sheet gives its pivots fresh ids and unique names', () => {
    const { t, id } = make()
    const copy = cmd.duplicateSheet(t.wb, t.sheetId)
    const p = copy.props.pivots![0]
    expect(p.id).not.toBe(id)
    expect(p.name).toBe('PivotTable2')
    expect(cmd.findPivot(t.wb, 'PivotTable1')!.pivot.id).toBe(id)
    cmd.refreshPivot(t.wb, copy.id, p.id)
  })
})

describe('pivot xlsx round-trip', () => {
  it('keeps the report as values and reopens it as a pivot', async () => {
    const { exportXlsx, importXlsx } = await import('../io/xlsx')
    const t = book({ A1: 'Region', B1: 'Sales', A2: 'East', B2: 10, A3: 'West', B3: 20, A4: 'East', B4: 5 })
    cmd.renameSheet(t.wb, t.sheetId, 'Data')
    const { sheetId } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:B4')! }, newSheet: true, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] })
    const pivotSheet = t.wb.getSheet(sheetId)!.name
    const back = await importXlsx(await exportXlsx(t.wb))
    const s = back.getSheetByName(pivotSheet)!
    expect(s.getValue(3, 0)).toBe('East')
    expect(s.getValue(3, 1)).toBe(15)
    const p = s.props.pivots![0]
    expect(p.name).toBe('PivotTable1')
    expect(p.source.sheetId).toBe(back.getSheetByName('Data')!.id)
    expect(p.rows).toEqual([{ field: 'Region' }])
    cmd.setCellInput(back, back.getSheetByName('Data')!.id, 1, 1, '100')
    cmd.refreshPivot(back, s.id, p.id)
    expect(s.getValue(3, 1)).toBe(105)
  })

  it('skips malformed sidecar definitions instead of aborting the import', async () => {
    const { exportXlsx, importXlsx } = await import('../io/xlsx')
    const JSZip = (await import('jszip')).default
    const t = book({ A1: 'Region', B1: 'Sales', A2: 'East', B2: 10, A3: 'West', B3: 20 })
    cmd.renameSheet(t.wb, t.sheetId, 'Data')
    const { sheetId } = cmd.createPivot(t.wb, { source: { sheetId: t.sheetId, range: parseRange('A1:B3')! }, newSheet: true, rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] })
    const pivotSheet = t.wb.getSheet(sheetId)!.name
    const zip = await JSZip.loadAsync(await exportXlsx(t.wb))
    let tampered = 0
    for (const path of Object.keys(zip.files).filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/.test(p))) {
      const xml = await zip.file(path)!.async('string')
      if (!xml.includes('Cellar metadata v1')) continue
      // [null, a number, a def without a source, a def with a bad agg] ahead of the real definition
      const junk = '[null,7,{&quot;id&quot;:&quot;x&quot;,&quot;name&quot;:&quot;Bad&quot;},{&quot;id&quot;:&quot;y&quot;,&quot;name&quot;:&quot;Bad2&quot;,&quot;source&quot;:{&quot;sheetId&quot;:&quot;Data&quot;,&quot;range&quot;:{&quot;start&quot;:{&quot;row&quot;:0,&quot;col&quot;:0},&quot;end&quot;:{&quot;row&quot;:2,&quot;col&quot;:1}}},&quot;location&quot;:{&quot;row&quot;:0,&quot;col&quot;:0},&quot;values&quot;:[{&quot;field&quot;:&quot;Sales&quot;,&quot;agg&quot;:&quot;bogus&quot;}]},'
      const next = xml.replace(/(?:&quot;|")pivots(?:&quot;|"):\[/, (m) => { tampered++; return m.slice(0, -1) + junk })
      zip.file(path, next)
    }
    expect(tampered).toBe(1)
    const buf = await zip.generateAsync({ type: 'uint8array' })
    const warn = console.warn
    const warnings: unknown[][] = []
    console.warn = (...a: unknown[]) => void warnings.push(a)
    let back: Awaited<ReturnType<typeof importXlsx>>
    try {
      back = await importXlsx(buf)
    } finally {
      console.warn = warn
    }
    const s = back.getSheetByName(pivotSheet)!
    expect(s.getValue(3, 0)).toBe('East')
    expect(s.props.pivots!.map((p) => p.name)).toEqual(['PivotTable1'])
    expect(warnings.length).toBe(4)
  })

  it('validates each definition field by field', async () => {
    const { sanitizePivotDef } = await import('./validate')
    const ids = (n: string) => (n === 'Data' ? 'sheet-1' : undefined)
    const good = { id: 'p', name: 'P', source: { sheetId: 'Data', range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } } }, location: { row: 2, col: 0 }, rows: [{ field: 'A' }], values: [{ field: 'B', agg: 'sum' }] }
    expect(sanitizePivotDef(good, ids)).toMatchObject({ id: 'p', source: { sheetId: 'sheet-1' }, cols: [], filters: [] })
    expect(sanitizePivotDef({ ...good, source: { ...good.source, sheetId: 'Gone' } }, ids)!.source.broken).toBe(true)
    for (const bad of [null, [], 'x', { ...good, id: 3 }, { ...good, location: { row: -1, col: 0 } }, { ...good, rows: 'A' }, { ...good, rows: [null] }, { ...good, source: { ...good.source, range: { start: { row: 5, col: 0 }, end: { row: 1, col: 0 } } } }]) {
      expect(sanitizePivotDef(bad, ids)).toBeNull()
    }
  })
})
