import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import type { ObjectProps } from '../shapes/types'
import type { ChartDef } from '../model/types'
import { VARIANTS } from '../charts/variants'
import { PIVOT_CHART_TYPES_REFUSED } from '../commands/charts'
import { resolveChartData } from '../charts/data'
import { buildScene } from '../charts/scene'
import { createEngine } from '../engine'
import { chartSchema } from './chartSchemas'
import { executeTool, type ToolContext } from './index'

function setup() {
  const wb = new Workbook(); createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = { wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true, setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: () => {}, replaceWorkbook: () => {} }
  const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args)
  const chart = (args: unknown) => call('chart', args)
  call('write_range', { range: 'A1:D5', values: [['Month', 'North', 'South', 'West'], ['Jan', 10, 20, 15], ['Feb', 12, 18, 25], ['Mar', 17, 11, 21], ['Apr', 14, 16, 30]] })
  const s = wb.sheets[0]
  return { wb, ctx, call, chart, s, only: () => s.props.charts[0] }
}

describe('Claude chart tool', () => {
  it('makes a chart from a range, beside the data, in one undo step', () => {
    const { wb, call, chart, s, only } = setup()
    const made = chart({ action: 'add', dataRange: 'A1:D5', data: { title: 'Sales' } })
    expect(only()).toMatchObject({ id: made.id, type: 'column', title: 'Sales', series: [{ values: 'Sheet1!$B$2:$B$5', categories: 'Sheet1!$A$2:$A$5' }, {}, {}] })
    expect(only().anchor.from).toMatchObject({ row: 0, col: 5 })
    chart({ action: 'add', dataRange: 'A1:D5', seriesIn: 'rows' })
    expect(s.props.charts[1].series).toHaveLength(4)
    expect(s.props.charts[1].anchor.from.row).toBeGreaterThan(only().anchor.to.row)
    call('undo'); call('undo'); expect(s.props.charts).toHaveLength(0)
    call('redo'); expect(only().title).toBe('Sales')
    expect(wb.canUndo).toBe(true)
  })

  it.each(VARIANTS.map((v) => [v.id]))('makes and draws the subtype %s', (id) => {
    const { wb, chart, s, only } = setup()
    chart({ action: 'add', dataRange: 'A1:D5', variant: id })
    const v = VARIANTS.find((x) => x.id === id)!
    expect(only().type).toBe(v.type)
    expect(only().stacked ?? 'none').toBe(v.stacked ?? 'none')
    expect(buildScene(only(), resolveChartData(wb, s.id, only()), 480, 288).shapes.length).toBeGreaterThan(3)
  })

  it('merges formatting into what is there, and null takes it away', () => {
    const { call, chart, only } = setup()
    const { id } = chart({ action: 'add', dataRange: 'A1:D5', data: { axes: { val: { max: 50, minorGrid: true } }, legend: 'top' } })
    chart({ action: 'update', id, data: { axes: { val: { max: null, min: 5 }, cat: { rotation: -45 } }, legend: null } })
    expect(only().axes).toEqual({ val: { min: 5, minorGrid: true }, cat: { rotation: -45 } })
    expect(only()).not.toHaveProperty('legend')
    call('undo'); expect(only().axes).toEqual({ val: { max: 50, minorGrid: true } }); expect(only().legend).toBe('top')
  })

  it('changes one series by its index and leaves the others', () => {
    const { chart, only } = setup()
    const { id } = chart({ action: 'add', dataRange: 'A1:D5' })
    chart({ action: 'update', id, data: { series: [{ index: 1, color: 'accent3 lumMod:75000', trendlines: [{ type: 'linear', equation: true }], errorBars: [{ type: 'percent', value: 5 }], labels: { value: true, position: 'outsideEnd' } }] } })
    expect(only().series).toHaveLength(3)
    expect(only().series[1]).toMatchObject({ values: 'Sheet1!$C$2:$C$5', color: 'accent3 lumMod:75000', trendlines: [{ type: 'linear', equation: true }], errorBars: [{ type: 'percent', show: 'both' }] })
    expect(only().series[0]).not.toHaveProperty('color')
    chart({ action: 'update', id, data: { series: [{ index: 1, trendlines: null }] } })
    expect(only().series[1]).not.toHaveProperty('trendlines')
    expect(() => chart({ action: 'update', id, data: { series: [{ index: 7, color: 'accent1' }] } })).toThrow('0 to 2')
  })

  it('changes the subtype, the data, the place and the size', () => {
    const { chart, only } = setup()
    const { id } = chart({ action: 'add', dataRange: 'A1:D5', data: { title: 'T' } })
    const gradient = { stops: [{ at: 0, color: 'accent1' }, { at: 1, color: '#FFFFFF' }], angle: 90 }
    chart({ action: 'update', id, data: { series: [{ index: 0, fill: { gradient } }] } })
    expect(only().series[0].fill).toEqual({ gradient })
    chart({ action: 'update', id, data: { series: [{ index: 0, color: '#FF0000' }] } })
    expect(only().series[0].fill?.gradient).toBeUndefined()
    expect(() => chart({ action: 'update', id, data: { type: 'map' } })).toThrow('only come from files')
    chart({ action: 'update', id, variant: 'lineStacked', dataRange: 'A1:B5', at: 'H20', width: 640, height: 200 })
    expect(only()).toMatchObject({ type: 'line', stacked: 'stacked', title: 'T', series: [{ values: 'Sheet1!$B$2:$B$5', color: '#FF0000' }], anchor: { from: { row: 19, col: 7 }, to: { row: 29 } } })
    const from = only().anchor.from
    chart({ action: 'update', id, height: 400 })
    expect(only().anchor.from).toEqual(from); expect(only().anchor.to.row).toBe(39)
  })

  it('keeps empty objects that switch an element on', () => {
    const { chart, only } = setup()
    chart({ action: 'add', dataRange: 'A1:D5', variant: 'line', data: { dropLines: {}, dataTable: {}, upDownBars: {} } })
    expect(only()).toMatchObject({ dropLines: {}, dataTable: {}, upDownBars: {} })
  })

  it('makes a combo with a type per series', () => {
    const { chart, only } = setup()
    chart({ action: 'add', data: { type: 'combo', series: [{ values: '=B2:B5', chartType: 'column' }, { values: 'Sheet1!C2:C5', chartType: 'area', secondaryAxis: true }] } })
    expect(only()).toMatchObject({ type: 'combo', series: [{ values: 'B2:B5', chartType: 'column' }, { chartType: 'area', secondaryAxis: true }] })
    expect(() => chart({ action: 'add', data: { type: 'combo', series: [{ values: 'B2:B5', chartType: 'pie' }] } })).toThrow('cannot have a series of type pie')
  })

  it('says what is wrong and changes nothing', () => {
    const { chart, s } = setup()
    expect(() => chart({ action: 'add', data: { series: [{ values: 'Nope!A1:A3' }] } })).toThrow('does not exist')
    expect(() => chart({ action: 'add', data: { series: [{ values: 'hello there' }] } })).toThrow('not a range')
    expect(() => chart({ action: 'add', dataRange: 'A1:D5', data: { axis: { min: 1 } } })).toThrow('axis')
    expect(() => chart({ action: 'add', dataRange: 'A1:D5', data: { area: { fill: { color: 'red' } } } })).toThrow('Colors are')
    expect(() => chart({ action: 'add', dataRange: 'A1:D5', variant: 'spiral' })).toThrow('Unknown variant')
    expect(() => chart({ action: 'add' })).toThrow('dataRange, pivot or data.series')
    expect(() => chart({ action: 'update', id: 'none', data: {} })).toThrow('not found')
    expect(s.props.charts).toHaveLength(0)
  })

  it('changes a chart from a file even where that goes past the limits here', () => {
    const { chart, s, only } = setup()
    const { id } = chart({ action: 'add', dataRange: 'A1:D5' })
    s.props.charts = [{ ...only(), series: only().series.map((x) => ({ ...x, line: { width: 2000 } })) }]
    chart({ action: 'update', id, data: { title: 'New' } })
    expect(only()).toMatchObject({ title: 'New', series: [{ line: { width: 2000 } }, {}, {}] })
    expect(() => chart({ action: 'update', id, data: { series: [{ index: 0, line: { width: 3000 } }] } })).toThrow()
  })

  it('makes chart sheets, moves charts, and says which sheets are charts', () => {
    const { wb, call, chart, s } = setup()
    const made = chart({ action: 'add', dataRange: 'A1:D5', newSheet: 'Big' })
    expect(made.sheet).toBe('Big')
    const sheets = call('get_workbook_overview').sheets as { name: string; chartSheet?: boolean }[]
    expect(sheets.map((x) => [x.name, x.chartSheet])).toEqual([['Big', true], ['Sheet1', undefined]])
    expect(() => chart({ action: 'remove', sheet: 'Big', id: made.id })).toThrow('Delete the sheet')
    expect(() => call('write_range', { sheet: 'Big', range: 'A1', values: [[1]] })).toThrow()
    chart({ action: 'move', sheet: 'Big', id: made.id, toSheet: 'Sheet1', at: 'F2' })
    expect(wb.sheets).toHaveLength(1); expect(s.props.charts[0].anchor.from).toMatchObject({ row: 1, col: 5 })
    chart({ action: 'move', id: made.id, newSheet: '' })
    expect(wb.sheets.map((x) => x.name)).toEqual(['Chart1', 'Sheet1'])
    call('undo'); expect(wb.sheets).toHaveLength(1); expect(s.props.charts).toHaveLength(1)
  })

  it('makes PivotCharts that follow their table', () => {
    const { wb, call, chart } = setup()
    const pivot = call('pivot_table', { action: 'create', source: 'A1:D5', name: 'P', rows: ['Month'], values: [{ field: 'North' }] })
    const home = wb.sheets.find((x) => x.props.pivots?.length)!
    const made = chart({ action: 'add', sheet: home.name, pivot: 'P', variant: 'bar', data: { title: 'By month' } })
    const def = home.props.charts[0]
    expect(def).toMatchObject({ id: made.id, type: 'bar', title: 'By month', pivot: { id: home.props.pivots![0].id } })
    expect(resolveChartData(wb, home.id, def).series[0].values).toEqual(expect.arrayContaining([10, 12, 17, 14]))
    expect(() => chart({ action: 'update', sheet: home.name, id: made.id, data: { series: [{ values: 'A1:A3' }] } })).toThrow('come from its PivotTable')
    chart({ action: 'update', sheet: home.name, id: made.id, data: { series: [{ index: 0, color: '#00FF00' }] } })
    expect(home.props.charts[0].series[0].color).toBe('#00FF00')
    for (const type of PIVOT_CHART_TYPES_REFUSED) expect(() => chart({ action: 'add', sheet: home.name, pivot: 'P', data: { type } })).toThrow('cannot show a PivotTable')
    expect(() => chart({ action: 'update', sheet: home.name, id: made.id, data: { type: 'scatter' } })).toThrow('PivotTable')
    expect(pivot).toBeTruthy()
  })

  it('explains itself without an undo step, and the schema knows every field of a chart', () => {
    const { chart, wb } = setup(), before = wb.canUndo
    const help = chart({ action: 'help' }) as { variants: Record<string, string> }
    expect(Object.keys(help.variants)).toHaveLength(VARIANTS.length)
    expect(wb.canUndo).toBe(before)
    // A field added to the model but not here does not compile.
    const all: Record<Exclude<keyof ChartDef, 'id' | Exclude<keyof ObjectProps, 'alt' | 'altTitle'>>, unknown> = chartSchema.shape
    const one: Record<keyof ChartDef['series'][number], unknown> = chartSchema.shape.series.element.shape
    const axis: Record<keyof NonNullable<NonNullable<ChartDef['axes']>['cat']>, unknown> = chartSchema.shape.axes.unwrap().shape.cat.unwrap().shape
    expect([all, one, axis].every(Boolean)).toBe(true)
  })
})
