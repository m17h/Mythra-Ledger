import { beforeEach, describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { book } from '../engine/testutil'
import { setUserRegion, regionOf, US } from '../locale/region'
import { parseRange } from '../model/address'
import type { Workbook } from '../model/workbook'
import { executeTool, type ToolContext } from './index'

const day = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569
let wb: Workbook, ctx: ToolContext
const call = (tool: string, args: Record<string, unknown> = {}) => executeTool(ctx, tool, args) as Record<string, any>
const data = () => wb.sheets[0]
const text = (r: number) => data().hiddenRows.has(r)
beforeEach(() => {
  wb = book({
    A1: 'Region', B1: 'Product', C1: 'Date', D1: 'Sales',
    A2: 'East', B2: 'Apple', C2: day(2023, 1, 5), D2: 10, A3: 'West', B3: 'Apple', C3: day(2023, 2, 7), D3: 20,
    A4: 'East', B4: 'Pear', C4: day(2023, 5, 1), D4: 5, A5: 'West', B5: 'Fig', C5: day(2024, 11, 2), D5: 15, A6: 'North', B6: null, C6: day(2024, 1, 9), D6: 7
  }).wb
  cmd.formatRange(wb, data().id, parseRange('C2:C6')!, { numberFormat: 'm/d/yyyy' })
  ctx = {
    wb, activeSheetId: data().id, selection: { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] },
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (s) => { ctx.selection = s }, replaceWorkbook: () => { throw new Error() }
  }
})
const pivots = () => {
  call('pivot_table', { action: 'create', source: 'Sheet1!A1:D6', destination: 'new', name: 'P1', rows: ['Region'], values: [{ field: 'Sales', agg: 'sum' }] })
  call('pivot_table', { action: 'create', source: 'Sheet1!A1:D6', destination: 'new', name: 'P2', rows: ['Product'], values: [{ field: 'Sales', agg: 'sum' }] })
}

describe('slicers with the shape tool', () => {
  beforeEach(() => { call('table', { action: 'add', range: 'A1:D6', hasHeaders: true, data: { name: 'Sales' } }) })
  it('adds one to a table, chooses, formats and deletes it', () => {
    const made = call('shape', { action: 'add', data: { name: 'Where', slicer: { table: 'Sales', field: 'Region', choose: ['West', 'North'], columns: 2, style: 'SlicerStyleDark2', caption: 'Regions' } } })
    expect(made).toMatchObject({ name: 'Where', slicer: { field: 'Region', table: 'Sales', chosen: ['North', 'West'], items: 3 } })
    expect([1, 2, 3, 4, 5].map(text)).toEqual([true, false, true, false, false])
    call('shape', { action: 'update', id: 'Where', data: { slicer: { toggle: ['North'], descending: true, buttonHeight: 30, header: false } } })
    const one = call('shape', { action: 'list', id: 'Where' })
    expect(one.slicer).toMatchObject({ chosen: ['West'], allItems: ['West', 'North', 'East'], descending: true })
    expect(one.details.slicer).toMatchObject({ columns: 2, style: 'SlicerStyleDark2', caption: 'Regions', rowHeight: 30, header: false })
    call('shape', { action: 'update', id: 'Where', data: { name: 'Place', slicer: { choose: 'all', caption: null } } })
    expect(call('shape', { action: 'list', id: 'Place' }).slicer).toMatchObject({ filtered: false, field: 'Region' })
    expect(data().hiddenRows.size).toBe(0)
    call('shape', { action: 'delete', id: 'Place' })
    expect(wb.props.slicers).toBeUndefined()
  })
  it('stands beside the data, moved by dx and dy, or where it is told', () => {
    const at = (id: string) => call('shape', { action: 'list', id }).range as string
    const a = call('shape', { action: 'add', data: { slicer: { table: 'Sales', field: 'Region' } } }), b = call('shape', { action: 'add', dx: 200, data: { slicer: { table: 'Sales', field: 'Product' } } }), c = call('shape', { action: 'add', at: 'H10:J20', data: { slicer: { table: 'Sales', field: 'Product' } } })
    expect(at(a.id)).toMatch(/^E1:/)
    expect(at(b.id)).not.toBe(at(a.id))
    expect(at(c.id)).toBe('H10:J20')
    expect([a.name, b.name, c.name]).toEqual(['Region', 'Product', 'Product 1'])
  })
  it('knows blanks, and says which item is missing', () => {
    const { id } = call('shape', { action: 'add', data: { slicer: { table: 'Sales', field: 'Product', choose: ['(blank)'] } } })
    expect([1, 2, 3, 4, 5].map(text)).toEqual([true, true, true, true, false])
    const undoSteps = wb.canUndo
    expect(() => call('shape', { action: 'update', id, data: { slicer: { choose: ['Plum'] } } })).toThrow(/no item “Plum”/)
    expect(wb.canUndo).toBe(undoSteps)
  })
  it('refuses what makes no sense', () => {
    const add = (slicer: object) => () => call('shape', { action: 'add', data: { slicer } })
    expect(add({ table: 'Sales' })).toThrow(/field/)
    expect(add({ table: 'Nope', field: 'Region' })).toThrow(/Table not found/)
    expect(add({ table: 'Sales', field: 'Nope' })).toThrow(/no column/)
    expect(add({ table: 'Sales', field: 'Date', timeline: true })).toThrow(/PivotTable/)
    expect(add({ table: 'Sales', field: 'Region', colour: 'red' })).toThrow()
    expect(add({ table: 'Sales', field: 'Region', choose: [] })).toThrow()
    const { id } = call('shape', { action: 'add', data: { slicer: { table: 'Sales', field: 'Region' } } }), set = (slicer: object) => () => call('shape', { action: 'update', id, data: { slicer } })
    expect(set({ field: 'Product' })).toThrow(/when it is added/)
    expect(set({ from: '2023-01-01' })).toThrow(/not for slicers/)
    expect(set({ style: 'Fancy' })).toThrow(/Unknown style/)
    expect(set({ choose: ['East'], toggle: ['West'] })).toThrow(/one of/)
    expect(set({ connect: ['P1'] })).toThrow()
    const box = call('shape', { action: 'add', preset: 'rect' })
    expect(() => call('shape', { action: 'update', id: box.id, data: { slicer: { columns: 2 } } })).toThrow(/does not apply/)
    expect(() => call('shape', { action: 'add', preset: 'rect', data: { slicer: { table: 'Sales', field: 'Region' } } })).toThrow(/one of/)
  })
  it('uses the invariant form whatever the region is, and says the region in the overview', () => {
    setUserRegion(regionOf('de-DE'))
    try {
      cmd.setCellInput(wb, data().id, 1, 3, '10,5')
      const { id } = call('shape', { action: 'add', data: { slicer: { table: 'Sales', field: 'Sales', choose: ['10.5'] } } })
      expect([1, 2, 3, 4, 5].map(text)).toEqual([false, true, true, true, true])
      expect(call('shape', { action: 'list', id }).slicer.chosen).toEqual(['10.5'])
      expect(call('get_workbook_overview').userRegion).toMatch(/^de-DE/)
    } finally { setUserRegion(US) }
  })
})

describe('slicers and timelines of PivotTables', () => {
  beforeEach(pivots)
  const on = (name: string) => wb.sheets.find((s) => s.props.pivots?.some((p) => p.name === name))!
  const sum = (name: string) => { const s = on(name), e = s.props.pivots!.find((p) => p.name === name)!.output!.end; return s.getValue(e.row, e.col) }
  it('connects one with several, and filters them all', () => {
    const { id } = call('shape', { action: 'add', sheet: on('P1').name, data: { slicer: { pivot: 'P1', field: 'Region', connect: ['P1', 'P2'], choose: ['East'], formulaName: 'Slicer_Where' } } })
    expect(call('shape', { action: 'list', sheet: on('P1').name, id }).slicer).toMatchObject({ pivots: ['P1', 'P2'], chosen: ['East'], formulaName: 'Slicer_Where' })
    expect([sum('P1'), sum('P2')]).toEqual([15, 15])
    call('shape', { action: 'update', sheet: on('P1').name, id, data: { slicer: { connect: ['P1'] } } })
    expect([sum('P1'), sum('P2')]).toEqual([15, 57])
  })
  it('filters with a timeline', () => {
    const sheet = on('P1').name, { id } = call('shape', { action: 'add', sheet, data: { slicer: { pivot: 'P1', field: 'Date', timeline: true, from: '2023-02-01', to: '2023-12-31', level: 'quarters', scrollbar: false } } })
    expect(call('shape', { action: 'list', sheet, id })).toMatchObject({ slicer: { from: '2023-02-01', to: '2023-12-31', data: { from: '2023-01-01', to: '2024-12-31' } }, details: { slicer: { level: 'quarters', scrollbar: false } } })
    expect(sum('P1')).toBe(25)
    expect(() => call('shape', { action: 'update', sheet, id, data: { slicer: { from: '2023-02-31' } } })).toThrow(/no day/)
    expect(() => call('shape', { action: 'update', sheet, id, data: { slicer: { from: '2024-01-01', to: '2023-01-01' } } })).toThrow(/after/)
    expect(() => call('shape', { action: 'update', sheet, id, data: { slicer: { choose: ['x'] } } })).toThrow(/from and to/)
    expect(() => call('shape', { action: 'add', sheet, data: { slicer: { pivot: 'P1', field: 'Region', timeline: true } } })).toThrow(/dates/)
  })
  it('is one undo step, and named in the overview', () => {
    call('shape', { action: 'add', sheet: on('P1').name, data: { slicer: { pivot: 'P1', field: 'Region', choose: ['East'], style: 'SlicerStyleLight3' } } })
    const s = call('get_workbook_overview').sheets.find((x: { name: string }) => x.name === on('P1').name)
    expect(s.slicers).toEqual([{ name: 'Region', field: 'Region', pivots: ['P1'] }])
    expect(s.shapes).toBeUndefined()
    call('undo')
    expect(wb.props.slicers).toBeUndefined()
    expect(on('P1').props.shapes ?? []).toEqual([])
    expect(on('P1').props.pivots![0].rows[0].hidden).toBeUndefined()
  })
})

describe('panes, views and texts of other regions', () => {
  it('splits the window and freezes it, never both', () => {
    call('freeze_panes', { rows: 3, cols: 1, split: true })
    expect(data().props).toMatchObject({ split: { x: 36 + 1 * data().props.defaultColWidth, y: 20 + 3 * data().props.defaultRowHeight, to: { row: 3, col: 1 } } })
    expect(call('get_workbook_overview').sheets[0].split).toEqual({ rows: 3, cols: 1 })
    call('freeze_panes', { rows: 1 })
    expect(data().props).toMatchObject({ freeze: { rows: 1, cols: 0 } })
    expect(data().props.split).toBeUndefined()
    call('freeze_panes', { split: true })
    expect(data().props.freeze ?? data().props.split).toBeUndefined()
  })
  it('keeps, shows and deletes custom views', () => {
    call('sheet_operation', { action: 'add', name: 'Two' })
    call('sheet_operation', { action: 'view', zoom: 150, gridlines: false })
    call('freeze_panes', { rows: 2, split: true })
    call('hide', { axis: 'row', from: 3, hidden: true })
    ctx.selection = { active: { row: 4, col: 1 }, ranges: [parseRange('B5')!] }
    call('sheet_operation', { action: 'save_view', name: 'Mine' })
    expect(call('get_workbook_overview').customViews).toEqual(['Mine'])
    const split = data().props.split
    call('sheet_operation', { action: 'view', zoom: 100, gridlines: true }); call('freeze_panes'); call('hide', { axis: 'row', from: 3, hidden: false })
    call('sheet_operation', { action: 'activate', sheet: 'Two' })
    ctx.selection = { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] }
    call('sheet_operation', { action: 'show_view', name: 'mine' })
    expect(data().props).toMatchObject({ zoom: 1.5, showGridlines: false, split })
    expect(data().hiddenRows.has(2)).toBe(true)
    expect(ctx.activeSheetId).toBe(data().id)
    expect(ctx.selection.active).toEqual({ row: 4, col: 1 })
    call('sheet_operation', { action: 'delete_view', name: 'Mine' })
    expect(() => call('sheet_operation', { action: 'show_view', name: 'Mine' })).toThrow(/no view/)
  })
  it('splits texts with the signs of a region', () => {
    call('write_range', { range: 'F1:F2', values: [["'1,5;24.12.2026"], ["'2,25;1.3.2026"]] })
    call('clean_data', { action: 'text_to_columns', range: 'F1:F2', region: 'de-DE' })
    expect([data().getValue(0, 5), data().getValue(0, 6), data().getValue(1, 6)]).toEqual([1.5, day(2026, 12, 24), day(2026, 3, 1)])
    expect(() => call('clean_data', { action: 'text_to_columns', range: 'F1', region: 'x y' })).toThrow(/Unknown region/)
  })
})

describe('replace as the dialog does', () => {
  it('changes constants and formulas, with wildcards and whole cells', () => {
    call('write_range', { range: 'H1:H4', values: [['a1b'], [15], ['=SUM(D2:D3)'], ['5']] })
    call('replace', { range: 'H1:H4', text: '5', replacement: '7', in: 'both' })
    expect([0, 1, 2, 3].map((r) => data().getValue(r, 7))).toEqual(['a1b', 17, 30, 7])
    call('replace', { range: 'H1:H4', text: 'a?b', replacement: 'x', in: 'both' })
    call('replace', { range: 'H1:H4', text: '7', replacement: '9', in: 'both', wholeCell: true })
    call('replace', { range: 'H1:H4', text: 'D3', replacement: 'D4', in: 'both' })
    expect([0, 1, 2, 3].map((r) => data().getValue(r, 7))).toEqual(['x', 17, 35, 9])
    expect(() => call('replace', { range: 'H1:H4', text: 'SUM(', replacement: 'SUM((', in: 'both' })).toThrow(/Invalid formula/)
    expect(data().getValue(2, 7)).toBe(35)
  })
})
