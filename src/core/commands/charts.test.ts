import { describe, expect, it } from 'vitest'
import { createEngine } from '../engine'
import { resolveChartData } from '../charts/data'
import { Workbook } from '../model/workbook'
import { addChart, addImage, deleteObjects, updateChart } from './objects'
import { addChartSheet, addPivotChart, createPivotChart, moveChart, uniqueChartSheetName } from './charts'
import { protectSheet, protectWorkbook, unprotectSheet } from './protection'
import { PROTECTED_CELL, PROTECTED_WORKBOOK } from '../model/protection'
import { addSheet, clearRange, createPivot, deletePivot, deleteRows, deleteSheet, duplicateSheet, setCellInput, renameSheet, updatePivot } from './index'

const A = { from: { row: 0, col: 5 }, to: { row: 10, col: 12 } }
function setup() {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const rows = [['Region', 'Year', 'Sales'], ['North', 2023, 10], ['South', 2023, 20], ['North', 2024, 30], ['South', 2024, 40], ['West', 2024, 5]]
  rows.forEach((r, i) => r.forEach((v, c) => setCellInput(wb, s.id, i, c, String(v))))
  return { wb, s }
}
const plotted = (wb: Workbook, sheetId: string, id: string) => {
  const chart = wb.getSheet(sheetId)!.props.charts.find((c) => c.id === id)!, d = resolveChartData(wb, sheetId, chart)
  return { cats: d.categories, series: d.series.map((x) => [x.name, x.values]), linked: !!chart.pivot }
}
const pivotOn = (wb: Workbook, s: { id: string }) => createPivot(wb, { source: { sheetId: s.id, range: { start: { row: 0, col: 0 }, end: { row: 5, col: 2 } } }, newSheet: true, style: 'PivotStyleLight16', rows: [{ field: 'Region' }], cols: [{ field: 'Year' }], values: [{ field: 'Sales', agg: 'sum' }] })

describe('moving charts', () => {
  it('moves a chart to another sheet; references without a sheet keep their cells', () => {
    const { wb, s } = setup(), id = addChart(wb, s.id, { type: 'column', anchor: A, series: [{ name: 'C1', values: 'C2:C6', categories: `${s.name}!$A$2:$A$6` }] })
    const other = addSheet(wb, 'Other'), before = plotted(wb, s.id, id)
    moveChart(wb, s.id, id, { sheetId: other.id, anchor: A })
    expect(s.props.charts).toHaveLength(0)
    expect(plotted(wb, other.id, id)).toEqual(before)
    wb.undo()
    expect(s.props.charts).toHaveLength(1); expect(wb.getSheet(other.id)!.props.charts).toHaveLength(0)
    wb.redo()
    expect(wb.getSheet(other.id)!.props.charts[0].id).toBe(id)
  })

  it('gives a chart its own sheet in front of the data, and back to a worksheet', () => {
    const { wb, s } = setup(), id = addChart(wb, s.id, { type: 'line', anchor: A, series: [{ values: `${s.name}!$C$2:$C$6` }] })
    const at = moveChart(wb, s.id, id, { newSheet: uniqueChartSheetName(wb) })
    expect(wb.sheets.map((x) => x.name)).toEqual(['Chart1', s.name])
    expect(wb.getSheet(at.sheetId)!.props.chartSheet).toBe(true)
    expect(plotted(wb, at.sheetId, id).series[0][1]).toEqual([10, 20, 30, 40, 5])
    moveChart(wb, at.sheetId, id, { sheetId: s.id, anchor: A })
    expect(wb.sheets).toHaveLength(1); expect(s.props.charts[0].id).toBe(id)
    wb.undo(); wb.undo()
    expect(wb.sheets).toHaveLength(1); expect(s.props.charts[0].anchor).toEqual(A)
  })

  it('refuses names that are taken or not allowed, and a second object on a chart sheet', () => {
    const { wb, s } = setup(), chart = { type: 'column' as const, series: [{ values: `${s.name}!$C$2:$C$6` }] }
    expect(() => addChartSheet(wb, chart, { name: s.name })).toThrow(/already exists/)
    expect(() => addChartSheet(wb, chart, { name: 'a/b' })).toThrow(/cannot contain/)
    const { sheetId, id } = addChartSheet(wb, chart)
    expect(() => addChart(wb, sheetId, { ...chart, anchor: A })).toThrow(/one chart/)
    expect(() => addImage(wb, sheetId, { src: 'data:image/png;base64,AA==', anchor: A })).toThrow(/one chart/)
    expect(() => deleteObjects(wb, sheetId, [id])).toThrow(/Delete the sheet/)
    updateChart(wb, sheetId, id, { title: 'x' }); expect(wb.getSheet(sheetId)!.props.charts[0].title).toBe('x')
  })

  it('has no cells on a chart sheet', () => {
    const { wb } = setup(), { sheetId } = addChartSheet(wb, { type: 'column', series: [] })
    expect(() => setCellInput(wb, sheetId, 0, 0, '1')).toThrow(/no cells/)
    expect(() => deleteRows(wb, sheetId, 0, 1)).toThrow(/no cells/)
    expect(() => wb.setRowHeight(sheetId, 0, 40)).toThrow(/no cells/)
    expect(wb.getSheet(sheetId)!.cells.size).toBe(0)
  })

  it('a copied sheet plots its own cells', () => {
    const { wb, s } = setup(), id = addChart(wb, s.id, { type: 'column', anchor: A, series: [{ name: `${s.name}!$C$1`, values: `${s.name}!$C$2:$C$6` }] })
    const copy = duplicateSheet(wb, s.id)
    setCellInput(wb, copy.id, 1, 2, '99')
    expect(plotted(wb, copy.id, copy.props.charts[0].id).series[0][1]).toEqual([99, 20, 30, 40, 5])
    expect(plotted(wb, s.id, id).series[0][1]).toEqual([10, 20, 30, 40, 5])
  })
})

describe('PivotCharts', () => {
  it('show the report and follow its layout and filters', () => {
    const { wb, s } = setup(), { sheetId, pivot } = pivotOn(wb, s), id = addPivotChart(wb, sheetId, pivot.id, {}, { sheetId, anchor: A })
    expect(plotted(wb, sheetId, id)).toEqual({ cats: ['North', 'South', 'West'], series: [['2023', [10, 20, null]], ['2024', [30, 40, 5]]], linked: true })
    updatePivot(wb, sheetId, pivot.id, { cols: [], rows: [{ field: 'Region', hidden: ['West'] }] })
    expect(plotted(wb, sheetId, id)).toEqual({ cats: ['North', 'South'], series: [['Total', [40, 60]]], linked: true })
    wb.undo()
    expect(plotted(wb, sheetId, id).series).toHaveLength(2)
  })

  it('stay linked when the table or its sheet is renamed', () => {
    const { wb, s } = setup(), { sheetId, pivot } = pivotOn(wb, s), id = addPivotChart(wb, sheetId, pivot.id, {}, { sheetId: s.id, anchor: A })
    updatePivot(wb, sheetId, pivot.id, { name: 'Renamed' }); renameSheet(wb, sheetId, 'Report here')
    const d = resolveChartData(wb, s.id, s.props.charts.find((c) => c.id === id)!)
    expect(d.pivot?.name).toBe('Renamed'); expect(d.series).toHaveLength(2)
  })

  it('are made together with their table in one step', () => {
    const { wb, s } = setup(), at = createPivotChart(wb, { source: { sheetId: s.id, range: { start: { row: 0, col: 0 }, end: { row: 5, col: 2 } } }, newSheet: true, style: 'PivotStyleLight16', rows: [{ field: 'Region' }], values: [{ field: 'Sales', agg: 'sum' }] }, { type: 'bar' })
    expect(plotted(wb, at.sheetId, at.chartId).series).toEqual([['Total', [40, 60, 5]]])
    wb.undo()
    expect(wb.sheets).toHaveLength(1)
  })

  it('refuse types a report cannot fill', () => {
    const { wb, s } = setup(), { sheetId, pivot } = pivotOn(wb, s)
    expect(() => addPivotChart(wb, sheetId, pivot.id, { type: 'scatter' }, { sheetId, anchor: A })).toThrow(/cannot show a PivotTable/)
  })

  it.each([
    ['deleted', (wb: Workbook, sheetId: string, id: string) => deletePivot(wb, sheetId, id)],
    ['deleted but its cells kept', (wb: Workbook, sheetId: string, id: string) => deletePivot(wb, sheetId, id, { keepValues: true })],
    ['cleared', (wb: Workbook, sheetId: string) => clearRange(wb, sheetId, { start: { row: 0, col: 0 }, end: { row: 40, col: 10 } }, 'all')],
    ['gone with its rows', (wb: Workbook, sheetId: string) => deleteRows(wb, sheetId, 0, 30)],
    ['gone with its sheet', (wb: Workbook, sheetId: string) => deleteSheet(wb, sheetId)]
  ])('become ordinary charts with the same numbers when the table is %s', (_n, gone) => {
    const { wb, s } = setup(), { sheetId, pivot } = pivotOn(wb, s), id = addPivotChart(wb, sheetId, pivot.id, {}, { sheetId: s.id, anchor: A })
    const was = plotted(wb, s.id, id)
    gone(wb, sheetId, pivot.id)
    const now = plotted(wb, s.id, id)
    expect(now.linked).toBe(false); expect(now.cats).toEqual(was.cats)
    expect(now.series.map(([n, v]) => [n, (v as (number | null)[]).map((x) => x ?? 0)])).toEqual(was.series.map(([n, v]) => [n, (v as (number | null)[]).map((x) => x ?? 0)]))
    wb.undo()
    expect(plotted(wb, s.id, id)).toEqual(was)
  })

  it('a copied sheet has a chart of the copied table', () => {
    const { wb, s } = setup(), { sheetId, pivot } = pivotOn(wb, s)
    addPivotChart(wb, sheetId, pivot.id, {}, { sheetId, anchor: A })
    const copy = duplicateSheet(wb, sheetId)
    expect(copy.props.charts[0].pivot!.id).toBe(copy.props.pivots![0].id)
    updatePivot(wb, copy.id, copy.props.pivots![0].id, { cols: [] })
    expect(plotted(wb, copy.id, copy.props.charts[0].id).series).toHaveLength(1)
    expect(plotted(wb, sheetId, wb.getSheet(sheetId)!.props.charts[0].id).series).toHaveLength(2)
  })
})

describe('charts on protected sheets', () => {
  it('refuses every change to them unless "Edit objects" is allowed', () => {
    const { wb, s } = setup(), id = addChart(wb, s.id, { type: 'column', anchor: A, series: [{ values: 'C2:C6' }] }), other = addSheet(wb, 'Other')
    const tries = [
      () => updateChart(wb, s.id, id, { title: 'x' }), () => moveChart(wb, s.id, id, { sheetId: other.id, anchor: A }), () => moveChart(wb, s.id, id, { newSheet: 'Big' }),
      () => addChart(wb, s.id, { type: 'line', anchor: A, series: [{ values: 'C2:C6' }] }), () => deleteObjects(wb, s.id, [id])
    ]
    protectSheet(wb, s.id)
    for (const t of tries) expect(t).toThrow(PROTECTED_CELL)
    expect(s.props.charts).toHaveLength(1)
    expect(wb.sheets.map((x) => x.name)).toEqual([s.name, 'Other'])
    unprotectSheet(wb, s.id)
    protectSheet(wb, s.id, ['allowEditObjects'])
    updateChart(wb, s.id, id, { title: 'x' })
    expect(s.props.charts[0].title).toBe('x')
  })
  it('no new chart sheets while the structure is protected', () => {
    const { wb } = setup()
    protectWorkbook(wb)
    expect(() => addChartSheet(wb, { type: 'column', series: [{ values: 'Sheet1!C2:C6' }] })).toThrow(PROTECTED_WORKBOOK)
  })
  it('a PivotTable deleted elsewhere still lets go of its chart there', () => {
    const { wb, s } = setup(), p = pivotOn(wb, s), other = addSheet(wb, 'Other')
    const id = addPivotChart(wb, p.sheetId, p.pivot.id, {}, { sheetId: other.id, anchor: A })
    protectSheet(wb, other.id)
    const before = plotted(wb, other.id, id)
    deletePivot(wb, p.sheetId, p.pivot.id)
    expect(plotted(wb, other.id, id)).toMatchObject({ cats: before.cats, linked: false })
    wb.undo()
    expect(plotted(wb, other.id, id)).toEqual(before)
  })
})
