import { beforeEach, describe, expect, it, vi } from 'vitest'
import * as cmd from '@core/commands'
import { resolveChartData } from '@core/charts/data'
import { buildScene } from '@core/charts/scene'
import { templateOf } from '@core/charts/presets'
import { variantById } from '@core/charts/variants'
import type { ChartDef } from '@core/model/types'
import { Workbook } from '@core/model/workbook'
import { registerActions } from '../commands/actions'
import { isEnabled, run } from '../commands/registry'
import { insertChart, registerObjectActions } from '../objects/objectActions'
import { installObjectSelectionTracking, useObjects } from '../objects/state'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { badRef, keepLooks, retype } from './chartData'
import { editChart } from './chartActions'
import { elementGroups } from './elementMenu'
import { selectElement, setShownChart, useCharts } from './state'
import { deleteTemplate, saveTemplate, useTemplates } from './templates'

registerActions()
registerObjectActions()
installObjectSelectionTracking()

let wb: Workbook
const sheet = () => wb.sheets[0], charts = () => sheet().props.charts
const until = (test: () => boolean) => vi.waitFor(() => { if (!test()) throw new Error('not yet') }, { timeout: 5000, interval: 2 })
const settled = async () => { for (let i = 0; i < 8; i++) await new Promise((r) => setTimeout(r, 0)) }
const range = { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }
beforeEach(() => {
  wb = new Workbook()
  const rows = [['', 'A', 'B'], ['x', '1', '2'], ['y', '3', '4'], ['z', '5', '9']], s = wb.sheets[0]
  wb.transact('seed', () => rows.forEach((r, i) => r.forEach((v, j) => cmd.setCellInput(wb, s.id, i, j, v))))
  useDoc.getState().setWorkbook(wb)
  useUi.setState({ editing: null, dialog: null, clip: null, message: null } as never)
  useObjects.setState({ selected: null, clipboard: null })
  useCharts.setState({ element: 'area', pane: false, typing: null })
})
async function insert(opts: Parameters<typeof insertChart>[0] = {}): Promise<ChartDef> {
  const id = insertChart({ range, ...opts })
  await until(() => charts().some((c) => c.id === id))
  return charts().find((c) => c.id === id)!
}

describe('inserting charts', () => {
  it('makes the subtype picked in one step, selected', async () => {
    const c = await insert({ variant: 'barStacked' })
    expect(c).toMatchObject({ type: 'bar', stacked: 'stacked', series: [{ values: 'Sheet1!$B$2:$B$4' }, {}] })
    expect(useObjects.getState().selected).toMatchObject({ id: c.id, kind: 'chart' })
    run('edit.undo'); await until(() => charts().length === 0)
    run('edit.redo'); await until(() => charts().length === 1)
  })
  it('a combo takes the types and axes chosen per series', async () => {
    expect((await insert({ variant: 'combo', mix: { 0: { chartType: 'area' }, 1: { chartType: 'line', secondaryAxis: true } } })).series).toMatchObject([{ chartType: 'area' }, { chartType: 'line', secondaryAxis: true }])
  })
  it('F11 puts a chart on its own sheet, where commands for cells are off', async () => {
    run('insert.chartSheet')
    await until(() => wb.sheets.length === 2)
    expect(wb.sheets[0]).toMatchObject({ name: 'Chart1', props: { chartSheet: true } })
    await until(() => useDoc.getState().activeSheetId === wb.sheets[0].id)
    expect(isEnabled('format.bold')).toBe(false); expect(isEnabled('insert.rows')).toBe(false)
    expect(isEnabled('edit.undo')).toBe(true); expect(isEnabled('chart.style')).toBe(true)
    run('edit.undo'); await until(() => wb.sheets.length === 1)
  })
})

describe('changing the selected chart', () => {
  it('style, layout, type and element colour are one undo step each', async () => {
    const id = (await insert({ type: 'column' })).id, now = () => charts().find((c) => c.id === id)!
    run('chart.variant', 'lineMarkers'); await until(() => now().type === 'line')
    run('chart.layout', 5); await until(() => !!now().dataTable)
    selectElement('series:1'); run('chart.fill', 'accent6'); run('chart.outline', 'accent6')
    await until(() => JSON.stringify(now().series[1]).includes('accent6'))
    expect(JSON.stringify(now().series[0])).not.toContain('accent6')
    expect(isEnabled('chart.deleteElement')).toBe(true)
    for (let i = 0; i < 12 && now(); i++) { run('edit.undo'); await settled() }
    expect(charts()).toHaveLength(0)
  })
  it('a change that changes nothing leaves no undo step', async () => {
    await insert({ type: 'column' })
    const before = wb.undoLabel
    editChart('Nothing', (d) => ({ type: d.type }))
    await settled()
    expect(wb.undoLabel).toBe(before)
  })
  it('the last series cannot be deleted, and says so', async () => {
    const id = (await insert({ type: 'column', range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } } })).id
    selectElement('series:0'); run('chart.deleteElement'); await settled()
    expect(charts().find((c) => c.id === id)!.series).toHaveLength(1)
  })
  it('the + menu switches elements on and off for the whole chart', async () => {
    const c = await insert({ type: 'line' }), data = resolveChartData(wb, sheet().id, c)
    setShownChart(c.id, { chart: c, data, scene: buildScene(c, data, 480, 288) })
    const done: string[] = [], groups = elementGroups(c, { chart: c, data, scene: buildScene(c, data, 480, 288) }, undefined, (label) => done.push(label), () => {})
    expect(groups.map((g) => g.id)).toEqual(expect.arrayContaining(['axes', 'axisTitles', 'title', 'labels', 'table', 'error', 'grid', 'legend', 'lines', 'trend', 'updown']))
    const pie = { ...c, type: 'pie' as const }
    expect(elementGroups(pie, undefined, undefined, () => {}, () => {}).map((g) => g.id)).not.toContain('axes')
    setShownChart(c.id, null)
  })
})

describe('templates', () => {
  it('a saved look is used by new and existing charts, and replaced by its name', async () => {
    const first = await insert({ variant: 'columnStacked' })
    saveTemplate(templateOf({ ...first, gapWidth: 20, legend: 'top', area: { fill: { color: 'accent2' } } }, 'House', 't1'))
    saveTemplate({ ...templateOf({ ...first, gapWidth: 30 }, 'house', 't2') })
    expect(useTemplates.getState().list.map((t) => t.id)).toEqual(['t2'])
    const made = await insert({ template: 't2' })
    expect(made).toMatchObject({ type: 'column', stacked: 'stacked', gapWidth: 30, series: [{ values: 'Sheet1!$B$2:$B$4' }, {}] })
    const other = await insert({ variant: 'line' })
    run('chart.template', 't2')
    await until(() => charts().find((c) => c.id === other.id)!.gapWidth === 30)
    deleteTemplate('t2'); expect(useTemplates.getState().list).toEqual([])
  })
})

describe('data of a chart', () => {
  it('another range keeps the looks but not what depends on the points', () => {
    const kept = keepLooks([{ values: 'A1:A3', color: '#112233', smooth: true, points: [{ index: 1 }], labels: { cells: 'C1:C3' }, errorBars: [{ show: 'both', type: 'custom', plus: 'D1:D3' }, { show: 'both', type: 'fixed', value: 1 }] }], [{ values: 'B1:B9' }, { values: 'C1:C9' }])
    expect(kept).toEqual([{ values: 'B1:B9', color: '#112233', smooth: true, errorBars: [{ show: 'both', type: 'fixed', value: 1 }] }, { values: 'C1:C9' }])
  })
  it('columns to scatter: the first column becomes the X values', async () => {
    const c = await insert({ type: 'column' }), p = await retype(wb, sheet().id, c, variantById('scatter')!)
    expect(p).toMatchObject({ type: 'scatter' }); expect(p.series!.every((s) => !s.categories)).toBe(true)
  })
  it('checks what is typed as a reference', () => {
    expect(badRef(wb, '=Sheet1!$A$1:$A$4', 'values')).toBeNull()
    expect(badRef(wb, '={1,2,3}', 'values')).toBeNull()
    expect(badRef(wb, 'Nope!A1', 'values')).toContain('does not exist')
    expect(badRef(wb, 'what', 'values')).toContain('not valid')
    expect(badRef(wb, ' ', 'values')).toContain('Type the values')
  })
})
