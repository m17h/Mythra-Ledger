import { beforeEach, describe, expect, it } from 'vitest'
import * as commands from '../commands'
import { applyAutoFilter } from '../commands/filter'
import * as objects from '../commands/objects'
import { book } from '../engine/testutil'
import { parseRange } from '../model/address'
import type { Workbook } from '../model/workbook'
import type { PivotDef } from '../pivot/types'

const cmd = { ...commands, ...objects, applyAutoFilter }
const day = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569
let wb: Workbook, data: string
beforeEach(() => {
  wb = book({
    A1: 'Region', B1: 'Product', C1: 'Date', D1: 'Sales',
    A2: 'East', B2: 'Apple', C2: day(2023, 1, 5), D2: 10,
    A3: 'West', B3: 'Apple', C3: day(2023, 2, 7), D3: 20,
    A4: 'East', B4: 'Pear', C4: day(2023, 5, 1), D4: 5,
    A5: 'West', B5: 'Fig', C5: day(2024, 11, 2), D5: 15,
    A6: 'North', B6: 'Fig', C6: day(2024, 1, 9), D6: 7
  }).wb
  data = wb.sheets[0].id
  cmd.formatRange(wb, data, parseRange('C2:C6')!, { numberFormat: 'm/d/yyyy' })
})
const pivot = (patch: Partial<PivotDef> = {}, at?: { sheetId: string; row: number; col: number }) => {
  const p = cmd.createPivot(wb, { source: { sheetId: data, range: parseRange('A1:D6')! }, ...(at ? { at } : { newSheet: true }) } as commands.CreatePivotInput)
  cmd.updatePivot(wb, p.sheetId, p.pivot.id, { rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }], ...patch } as Partial<PivotDef>)
  return { sheet: p.sheetId, id: p.pivot.id }
}
const def = (id: string) => cmd.findPivot(wb, id)!.pivot
const total = (id: string) => { const at = cmd.findPivot(wb, id)!, e = at.pivot.output!.end; return wb.getSheet(at.sheetId)!.getValue(e.row, e.col) }
const shape = (sheet: string, id: string) => wb.getSheet(sheet)!.props.shapes!.find((s) => s.id === id)!
const state = (sheet: string, id: string) => { const c = shape(sheet, id).slicer!.cache; return cmd.slicerData(wb, [c])[c] }
const items = (sheet: string, id: string) => state(sheet, id).items.map((x) => `${x.text}${x.on ? '+' : '-'}${x.data ? '' : '~'}`).join(' ')
const add = (sheet: string, id: string, field: string, timeline = false) => cmd.insertSlicers(wb, sheet, { target: { pivot: id }, fields: [field], timeline })[0]
const table = () => cmd.createTable(wb, data, parseRange('A1:D6')!)

describe('slicers of tables', () => {
  let t: string, s: string
  beforeEach(() => { t = table(); s = cmd.insertSlicers(wb, data, { target: { table: t }, fields: ['Region'] })[0] })
  const hidden = () => [...wb.getSheet(data)!.hiddenRows].sort()

  it('lists the items and filters the table', () => {
    expect(items(data, s)).toBe('East+ North+ West+')
    cmd.pickSlicer(wb, data, s, { items: ['West'] })
    expect(items(data, s)).toBe('East- North- West+')
    expect(hidden()).toEqual([1, 3, 5])
    cmd.pickSlicer(wb, data, s, { items: ['East'], toggle: true })
    expect(hidden()).toEqual([5])
    cmd.pickSlicer(wb, data, s, 'clear')
    expect(hidden()).toEqual([])
    expect(state(data, s).filtered).toBe(false)
  })
  it('is the same filter as the arrows of the table, through undo and redo', () => {
    const hit = wb.getSheet(data)!.props.tables[0]
    cmd.applyAutoFilter(wb, data, { range: parseRange('A1:D6')!, columns: { 0: { values: ['North'] } } }, 'Filter', hit.id)
    expect(items(data, s)).toBe('East- North+ West-')
    cmd.pickSlicer(wb, data, s, { items: ['East'] })
    wb.undo()
    expect(items(data, s)).toBe('East- North+ West-')
    wb.redo()
    expect(items(data, s)).toBe('East+ North- West-')
  })
  it('marks items the other filters leave nothing of, as set', () => {
    const p = cmd.insertSlicers(wb, data, { target: { table: t }, fields: ['Product'] })[0]
    cmd.pickSlicer(wb, data, s, { items: ['North'] })
    expect(items(data, p)).toBe('Fig+ Apple+~ Pear+~')
    cmd.setSlicerSettings(wb, data, p, { noData: 'hide' })
    expect(items(data, p)).toBe('Fig+')
    cmd.setSlicerSettings(wb, data, p, { noData: 'inPlace', descending: true })
    expect(items(data, p)).toBe('Pear+~ Fig+ Apple+~')
    cmd.setSlicerSettings(wb, data, p, { noData: 'plain', descending: undefined })
    expect(items(data, p)).toBe('Apple+ Fig+ Pear+')
  })
  it('filters days and says when the filter is of another kind', () => {
    const d = cmd.insertSlicers(wb, data, { target: { table: t }, fields: ['Date'] })[0]
    cmd.pickSlicer(wb, data, d, { items: [state(data, d).items[0].label] })
    expect(hidden()).toEqual([2, 3, 4, 5])
    cmd.applyAutoFilter(wb, data, { range: parseRange('A1:D6')!, columns: { 2: { custom: [{ operator: '>', value: '45000' }] } } }, 'Filter', t)
    expect(state(data, d)).toMatchObject({ other: true, filtered: true })
  })
  it('follows the name of the column and goes with the column, the table or the range', () => {
    cmd.renameTableColumn(wb, t, 0, 'Area')
    expect(state(data, s).title).toBe('Area')
    const slicers = () => wb.getSheet(data)!.props.shapes?.length ?? 0
    cmd.deleteTableColumns(wb, t, 0, 0)
    expect([slicers(), wb.props.slicers]).toEqual([0, undefined])
    wb.undo()
    expect([slicers(), wb.props.slicers?.length]).toEqual([1, 1])
    cmd.convertTableToRange(wb, t)
    expect(slicers()).toBe(0)
    wb.undo()
    expect(items(data, s)).toBe('East+ North+ West+')
  })
  it('refuses timelines, unknown columns and tables without a header', () => {
    expect(() => cmd.insertSlicers(wb, data, { target: { table: t }, fields: ['Date'], timeline: true })).toThrow(/PivotTables/)
    expect(() => cmd.insertSlicers(wb, data, { target: { table: t }, fields: ['Nope'] })).toThrow(/no column/)
    expect(() => cmd.insertSlicers(wb, data, { target: { table: t }, fields: [] })).toThrow(/at least one/)
    cmd.setTableOptions(wb, t, { headerRow: false })
    expect(state(data, s).off).toMatch(/header/)
    expect(() => cmd.pickSlicer(wb, data, s, { items: ['East'] })).toThrow(/header/)
  })
  it('is copied with the sheet and filters the copy', () => {
    const copy = cmd.duplicateSheet(wb, data)
    const s2 = copy.props.shapes![0]
    expect(s2.slicer!.cache).not.toBe(shape(data, s).slicer!.cache)
    expect(s2.name).toBe('Region 1')
    cmd.pickSlicer(wb, copy.id, s2.id, { items: ['East'] })
    expect(items(copy.id, s2.id)).toBe('East+ North- West-')
    expect(items(data, s)).toBe('East+ North+ West+')
  })
  it('is another view of the same filter when pasted, and comes back after a cut', () => {
    const one = cmd.copyObjects(wb, data, [s])
    const [s2] = cmd.pasteObjects(wb, data, one, { by: { x: 20, y: 20 } }, 'a')
    cmd.pickSlicer(wb, data, s2, { items: ['East'] })
    expect(items(data, s)).toBe('East+ North- West-')
    expect(shape(data, s2).name).toBe('Region 1')
    cmd.deleteObjects(wb, data, [s, s2])
    expect(wb.props.slicers).toBeUndefined()
    const [s3] = cmd.pasteObjects(wb, data, one, { by: { x: 0, y: 0 } }, 'b')
    expect(items(data, s3)).toBe('East+ North- West-')
  })
})

describe('slicers of PivotTables', () => {
  it('filter a field in the report, together with its menu', () => {
    const p = pivot(), s = add(p.sheet, p.id, 'Region')
    cmd.pickSlicer(wb, p.sheet, s, { items: ['East'] })
    expect(def(p.id).rows[0].hidden).toEqual(['West', 'North'])
    expect(total(p.id)).toBe(15)
    cmd.updatePivot(wb, p.sheet, p.id, { rows: [{ field: 'Region', hidden: ['East'] }] })
    expect(items(p.sheet, s)).toBe('East- North+ West+')
    wb.undo()
    expect(items(p.sheet, s)).toBe('East+ North- West-')
    cmd.refreshPivot(wb, p.sheet, p.id)
    expect(items(p.sheet, s)).toBe('East+ North- West-')
    cmd.pickSlicer(wb, p.sheet, s, 'clear')
    expect(total(p.id)).toBe(57)
  })
  it('filter a field that is not in the report, or a report filter', () => {
    const p = pivot(), s = add(p.sheet, p.id, 'Product'), r = add(p.sheet, p.id, 'Region')
    cmd.pickSlicer(wb, p.sheet, s, { items: ['Apple'] })
    expect(total(p.id)).toBe(30)
    expect(items(p.sheet, r)).toBe('East+ West+ North+~')
    cmd.updatePivot(wb, p.sheet, p.id, { filters: [{ field: 'Product' }] })
    expect(def(p.id).filters[0].selected).toEqual(['Apple'])
    expect(total(p.id)).toBe(30)
    cmd.updatePivot(wb, p.sheet, p.id, { filters: [] })
    expect(total(p.id)).toBe(30)
    expect(items(p.sheet, s)).toBe('Apple+ Fig- Pear-')
    cmd.deleteObjects(wb, p.sheet, [s])
    expect(total(p.id)).toBe(57)
    wb.undo()
    expect(total(p.id)).toBe(30)
  })
  it('drive several PivotTables with the same data', () => {
    const p = pivot(), q = pivot({ rows: [{ field: 'Product' }] }), s = add(p.sheet, p.id, 'Region'), cache = shape(p.sheet, s).slicer!.cache
    cmd.pickSlicer(wb, p.sheet, s, { items: ['West'] })
    expect(cmd.slicerConnections(wb, cache).map((c) => c.on)).toEqual([true, false])
    cmd.connectSlicer(wb, cache, [p.id, q.id])
    expect(total(q.id)).toBe(35)
    cmd.pickSlicer(wb, p.sheet, s, { items: ['East'] })
    expect([total(p.id), total(q.id)]).toEqual([15, 15])
    // Changing the filter in one of them changes the slicer, and with it the other.
    cmd.updatePivot(wb, p.sheet, p.id, { rows: [{ field: 'Region', hidden: ['East'] }] })
    expect([total(p.id), total(q.id)]).toEqual([42, 42])
    wb.undo()
    expect([total(p.id), total(q.id)]).toEqual([15, 15])
    cmd.connectSlicer(wb, cache, [p.id])
    expect([total(p.id), total(q.id)]).toEqual([15, 57])
    expect(() => cmd.connectSlicer(wb, cache, ['nope'])).toThrow(/share its data/)
    // Once connected they share their data, whatever is done to one of them.
    cmd.updatePivot(wb, p.sheet, p.id, { groups: [{ name: 'Area', base: 'Region', by: 'items', groups: [{ name: 'Both', items: ['East', 'West'] }] }] })
    expect(def(q.id).groups).toHaveLength(1)
  })
  it('go with their last PivotTable, and come back with undo', () => {
    const p = pivot(), q = pivot(), s = add(data, p.id, 'Region')
    cmd.connectSlicer(wb, shape(data, s).slicer!.cache, [p.id, q.id])
    cmd.deletePivot(wb, p.sheet, p.id)
    expect(state(data, s).off).toBeUndefined()
    cmd.deleteSheet(wb, q.sheet)
    expect(wb.getSheet(data)!.props.shapes ?? []).toEqual([])
    expect(wb.props.slicers).toBeUndefined()
    wb.undo()
    expect(state(data, s).off).toBeUndefined()
  })
  it('keep standing when they are disconnected, and say so', () => {
    const p = pivot(), s = add(data, p.id, 'Region')
    cmd.connectSlicer(wb, shape(data, s).slicer!.cache, [])
    expect(state(data, s).off).toMatch(/not connected/)
    expect(() => cmd.pickSlicer(wb, data, s, { items: ['East'] })).toThrow(/not connected/)
  })
  it('are copied with the sheet of their PivotTable', () => {
    const p = pivot(), s = add(p.sheet, p.id, 'Region')
    cmd.pickSlicer(wb, p.sheet, s, { items: ['East'] })
    const copy = cmd.duplicateSheet(wb, p.sheet), s2 = copy.props.shapes![0], q = copy.props.pivots![0]
    cmd.pickSlicer(wb, copy.id, s2.id, { items: ['West'] })
    expect([total(p.id), total(q.id)]).toEqual([15, 35])
    expect(wb.props.slicers!.map((c) => c.name)).toEqual(['Slicer_Region', 'Slicer_Region1'])
    void s
  })
})

describe('timelines', () => {
  it('filter by whole days, wherever the field is', () => {
    const p = pivot(), s = add(p.sheet, p.id, 'Date', true)
    expect(state(p.sheet, s).line).toEqual({ min: day(2023, 1, 1), max: day(2024, 12, 31) })
    cmd.pickSlicer(wb, p.sheet, s, { from: day(2023, 2, 1), to: day(2023, 12, 31) })
    expect(total(p.id)).toBe(25)
    expect(state(p.sheet, s).line).toMatchObject({ from: day(2023, 2, 1), to: day(2023, 12, 31) })
    cmd.updatePivot(wb, p.sheet, p.id, { cols: [{ field: 'Date' }] })
    expect(total(p.id)).toBe(25)
    expect(def(p.id).cols[0].labelFilter).toMatchObject({ op: 'between', date: true })
    cmd.pickSlicer(wb, p.sheet, s, 'clear')
    expect(total(p.id)).toBe(57)
  })
  it('show their level and place without touching the filter, as one undo step', () => {
    const p = pivot(), s = add(p.sheet, p.id, 'Date', true)
    cmd.showTimeline(wb, p.sheet, s, { level: 'years', scroll: day(2024, 1, 1) })
    expect(shape(p.sheet, s).slicer).toMatchObject({ level: 'years', scroll: day(2024, 1, 1) })
    wb.undo()
    expect(shape(p.sheet, s).slicer!.level).toBe('months')
  })
  it('need dates', () => { const p = pivot(); expect(() => add(p.sheet, p.id, 'Region', true)).toThrow(/dates/) })
})

describe('protection', () => {
  it('lets a slicer be used when PivotTables may be and the slicer is not locked', () => {
    const p = pivot(), s = add(p.sheet, p.id, 'Region')
    cmd.updateObjects(wb, p.sheet, [{ id: s, set: { locked: false } }])
    cmd.protectSheet(wb, p.sheet, ['allowPivotTables'])
    cmd.pickSlicer(wb, p.sheet, s, { items: ['East'] })
    expect(total(p.id)).toBe(15)
    cmd.unprotectSheet(wb, p.sheet)
    cmd.protectSheet(wb, p.sheet, [])
    expect(() => cmd.pickSlicer(wb, p.sheet, s, { items: ['West'] })).toThrow()
  })
  it('does not react when it is locked', () => {
    const t = table(), s = cmd.insertSlicers(wb, data, { target: { table: t }, fields: ['Region'] })[0]
    cmd.protectSheet(wb, data, ['allowAutoFilter'])
    expect(() => cmd.pickSlicer(wb, data, s, { items: ['East'] })).toThrow()
    cmd.unprotectSheet(wb, data)
    cmd.updateObjects(wb, data, [{ id: s, set: { locked: false } }])
    cmd.protectSheet(wb, data, ['allowAutoFilter'])
    cmd.pickSlicer(wb, data, s, { items: ['East'] })
    expect(items(data, s)).toBe('East+ North- West-')
  })
})
