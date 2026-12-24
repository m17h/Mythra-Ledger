/**
 * Commands for charts beyond objects/objectActions.ts: the selected element, layouts, styles,
 * templates, chart sheets, PivotCharts and pictures. Every change of a chart goes through editChart.
 */
import { anchorAt } from '@core/charts/anchor'
import type { ChartColor, DashStyle } from '@core/charts/types'
import { deleteElement, fillOf, lineOf, listElements, parseElement, resetElement, setFill, setLine, type ChartPatch } from '@core/charts/edit'
import { DEFAULT_CHART_H, DEFAULT_CHART_W } from '@core/charts/fromRange'
import { applyLayout, applyStyle, applyTemplate } from '@core/charts/presets'
import { variantById, variantPatch } from '@core/charts/variants'
import type { RangeAddress } from '@core/model/address'
import type { ChartDef } from '@core/model/types'
import { newId } from '@core/model/workbook'
import { cellPivot, usePivotMenu, type PivotHit } from '../analysis/pivotCalls'
import { dataRegion } from '../commands/actions'
import { register, setCommandGate, type CommandDef } from '../commands/registry'
import { focusGrid, gridCtl } from '../grid/controller'
import { chartsCmd, objectsCmd } from '../host/cmd'
import { hostFor } from '../host/current'
import { after, docCall, docQuery, type Maybe } from '../host/route'
import { useObjects } from '../objects/state'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { copyChartPicture, saveChartPicture } from './picture'
import { currentChart, installChartTracking, selectElement, shownChart, useCharts } from './state'
import { useTemplates } from './templates'

const doc = () => { const d = useDoc.getState(); return { wb: d.workbook, sheetId: d.activeSheetId, sheet: d.workbook.getSheet(d.activeSheetId) ?? d.workbook.sheets[0], sel: d.selection } }
const message = (e: unknown): void => void useUi.getState().showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e))

/** Change the selected chart: one undo step. The patch is made from the chart as it is now. */
export function editChart(label: string, patch: ChartPatch | ((def: ChartDef, element: string) => ChartPatch | null)): void {
  const cur = currentChart()
  if (!cur) return
  const p = typeof patch === 'function' ? patch(cur.chart, cur.element) : patch
  if (!p || (Object.keys(p) as (keyof ChartDef)[]).every((k) => JSON.stringify(p[k]) === JSON.stringify(cur.chart[k]))) return
  objectsCmd.updateChart(doc().wb, cur.sheetId, cur.chart.id, p, { label })
}

/** Open the Format pane, for an element of the chart. */
export function openFormat(element?: string): void {
  if (element) selectElement(element)
  useCharts.setState({ pane: true })
}

/** Is a chart sheet showing? It has no cells, so most commands have nothing to work on. */
export const onChartSheet = (): boolean => !!doc().sheet?.props.chartSheet
const ON_CHART_SHEET = /^(file|sheet|chart|claude|app|view|nav|recovery|help)\./
const NOT_THERE = new Set(['view.freezePanes', 'view.unfreezePanes', 'view.freezeTopRow', 'view.freezeFirstCol', 'view.showFormulas', 'view.zoomSelection', 'view.split', 'sheet.protect', 'view.pageBreaks', 'view.normal', 'view.pageLayout'])
const ALSO = new Set(['edit.undo', 'edit.redo', 'edit.copy', 'edit.paste', 'edit.cancel', 'insert.sheet', 'delete.sheet', 'pivot.refresh', 'pivot.fieldList', 'data.refreshAll'])
export const allowedOnChartSheet = (id: string): boolean => (ON_CHART_SHEET.test(id) && !NOT_THERE.has(id)) || ALSO.has(id)

/** Show a chart: its sheet, selected, with the Chart Design tab. */
export function showChart(sheetId: string, id: string): void {
  if (doc().sheetId !== sheetId) useDoc.getState().setActiveSheet(sheetId)
  useObjects.getState().select({ sheetId, id, kind: 'chart' })
  useUi.getState().set({ ribbonTab: 'chartDesign', ribbonCollapsed: false })
}

export interface NewChart { type?: ChartDef['type']; stacked?: ChartDef['stacked']; variant?: string; template?: string }
const typeOf = (c: NewChart) => (c.variant ? variantById(c.variant)?.type : undefined) ?? (c.template ? useTemplates.getState().list.find((t) => t.id === c.template)?.chart.type : undefined) ?? c.type
/** The subtype or template put on a new chart. */
export function dressed<T extends Omit<ChartDef, 'id' | 'anchor'>>(def: T, c: NewChart): T {
  const v = c.variant ? variantById(c.variant) : undefined, t = c.template ? useTemplates.getState().list.find((x) => x.id === c.template) : undefined
  let out = def
  if (v) out = { ...out, ...variantPatch(v, out) }
  else if (c.stacked && c.stacked !== 'none') out = { ...out, stacked: c.stacked }
  if (t) out = { ...out, ...applyTemplate(out as unknown as ChartDef, t) }
  return Object.fromEntries(Object.entries(out).filter(([, x]) => x !== undefined)) as T
}

/** Alt+F1 / Insert › Chart on a PivotTable: a chart of it, beside it. */
export function insertPivotChart(hit: PivotHit, c: NewChart = {}): string | null {
  const { wb, sheetId } = doc(), id = newId('chart'), out = hit.pivot.output, g = gridCtl.current?.viewport()?.geom
  const row = out?.start.row ?? hit.pivot.location.row, col = (out?.end.col ?? hit.pivot.location.col) + 2
  const anchor = g ? anchorAt(row, col, DEFAULT_CHART_W, DEFAULT_CHART_H, g.cols, g.rows, g.zoom) : { from: { row, col, dx: 0, dy: 0 }, to: { row: row + 15, col: col + 8, dx: 0, dy: 0 } }
  const type = typeOf(c) ?? 'column'
  if (chartsCmd.PIVOT_CHART_TYPES_REFUSED.has(type)) { message('This chart type cannot show a PivotTable. Choose a column, bar, line, area, pie, doughnut, radar or combo chart, or copy the data out of the PivotTable first.'); return null }
  const looks = c.template ? useTemplates.getState().list.find((t) => t.id === c.template)?.chart : undefined
  chartsCmd.addPivotChart(wb, hit.sheetId, hit.pivot.id, { ...looks, type, ...(c.stacked && !c.variant ? { stacked: c.stacked } : {}), ...(c.variant ? { variant: c.variant } : {}), id }, { sheetId, anchor })
  showChart(sheetId, id)
  return id
}

/** F11: a chart of the selected data on a sheet of its own. */
function insertChartSheet(): void {
  const { wb, sheetId, sheet } = doc(), id = newId('chart'), at = newId('sheet'), hit = cellPivot()
  const place = (def: Omit<ChartDef, 'id' | 'anchor'>) => after(docCall(wb, 'charts', 'addChartSheet', chartsCmd.addChartSheet, [{ ...def, id }, { before: sheetId, sheetId: at }]), () => showChart(at, id))
  if (hit) {
    void after(docCall(wb, 'charts', 'pivotChartDef', chartsCmd.pivotChartDef, [hit.sheetId, hit.pivot.id, {}], true), place)
    return
  }
  const range$: Maybe<RangeAddress | null> = hostFor(wb) ? docQuery<RangeAddress | null>('dataRegion') : dataRegion()
  void after(range$, (range) => after(range ? docQuery<Omit<ChartDef, 'id' | 'anchor'>>('chartFromRange', { sheetId: sheet.id, range }) : { type: 'column' as const, series: [] }, place))
}

/** Delete with an element selected: the element; with the whole chart selected this is not handled. */
export function deleteSelectedElement(): boolean {
  const cur = currentChart()
  if (!cur || cur.element === 'area') return false
  const p = deleteElement(cur.chart, cur.element)
  if (p) { editChart('Delete chart element', p); selectElement('area') } else message(parseElement(cur.element).kind === 'series' ? (cur.chart.pivot ? 'The series of a PivotChart come from its PivotTable. Filter the PivotTable instead.' : 'A chart needs at least one series.') : 'This part of the chart cannot be deleted.')
  return true
}

/** Up and Down go through the elements of a chart, Left and Right through the points of a series. */
export function stepElement(key: 'ArrowUp' | 'ArrowDown' | 'ArrowLeft' | 'ArrowRight'): boolean {
  const cur = currentChart()
  if (!cur || cur.element === 'area') return false
  const shown = shownChart(cur.chart.id), e = parseElement(cur.element)
  if (key === 'ArrowUp' || key === 'ArrowDown') {
    const all = listElements(cur.chart, shown?.scene), own = e.kind === 'point' ? `series:${e.series}` : e.kind === 'label' ? `labels:${e.series}` : cur.element
    const i = Math.max(0, all.indexOf(own))
    selectElement(all[(i + (key === 'ArrowUp' ? 1 : all.length - 1)) % all.length])
  } else if (e.kind === 'series' || e.kind === 'point') {
    const n = shown?.data.series[e.series!]?.values.length ?? 0
    if (n) selectElement(`point:${e.series}:${e.kind === 'series' ? (key === 'ArrowRight' ? 0 : n - 1) : (e.index! + (key === 'ArrowRight' ? 1 : n - 1)) % n}`)
  }
  return true
}

/** Open the drop-down of a field button; `data` = "area:index". */
export function openFieldButton(chartId: string, button: string, x: number, y: number): void {
  const p = shownChart(chartId)?.data.pivot, [area, index] = button.split(':')
  if (!p || p.missing) return
  if (area === 'values') { useUi.getState().openDialog({ type: 'pivotValueField', sheetId: p.sheetId, pivotId: p.id, index: Number(index) }); return }
  usePivotMenu.setState({ open: { sheetId: p.sheetId, pivotId: p.id, area: area as 'rows' | 'cols' | 'filters', fields: [Number(index)], x, y } })
}

export function registerChartActions(): void {
  installChartTracking()
  setCommandGate((id) => !onChartSheet() || allowedOnChartSheet(id))
  const has = () => !!currentChart()
  const C = (id: string, label: string, run: CommandDef['run'], enabled: () => boolean = has, shortcut?: string): CommandDef => ({ id, label, run, enabled, ...(shortcut ? { shortcut } : {}) })
  const canFill = () => { const c = currentChart(); return !!c && !!fillOf(c.chart, c.element) }, canLine = () => { const c = currentChart(); return !!c && !!lineOf(c.chart, c.element) }
  register([
    C('insert.chartSheet', 'Chart on a New Sheet', insertChartSheet, () => !useUi.getState().editing, 'F11'),
    C('insert.pivotChart', 'PivotChart…', () => { const hit = cellPivot(); if (hit) insertPivotChart(hit); else useUi.getState().openDialog({ type: 'pivotCreate', chart: true }) }, () => !useUi.getState().editing),
    C('chart.format', 'Format Selection', (arg) => openFormat(typeof arg === 'string' ? arg : undefined), has, 'Mod+1'),
    C('chart.formatPane', 'Format Pane', () => { const open = useCharts.getState().pane; useCharts.setState({ pane: !open }); if (open) focusGrid() }),
    C('chart.select', 'Chart Elements', (arg) => selectElement(String(arg))),
    C('chart.deleteElement', 'Delete', () => void deleteSelectedElement(), () => (currentChart()?.element ?? 'area') !== 'area'),
    C('chart.layout', 'Quick Layout', (arg) => editChart('Quick layout', (d) => applyLayout(d, Number(arg)))),
    C('chart.style', 'Chart Styles', (arg) => editChart('Chart style', (d) => applyStyle(d, String(arg)))),
    C('chart.variant', 'Change Chart Type', (arg) => { const v = variantById(String(arg)); if (v) editChart('Change chart type', (d) => variantPatch(v, d)) }),
    C('chart.template', 'Templates', (arg) => { const t = useTemplates.getState().list.find((x) => x.id === arg); if (t) editChart('Apply template', (d) => applyTemplate(d, t)) }),
    C('chart.saveTemplate', 'Save as Template…', () => { const c = currentChart(); if (c) useUi.getState().openDialog({ type: 'chartTemplate', sheetId: c.sheetId, chartId: c.chart.id }) }),
    C('chart.move', 'Move Chart…', () => { const c = currentChart(); if (c) useUi.getState().openDialog({ type: 'moveChart', sheetId: c.sheetId, chartId: c.chart.id }) }),
    C('chart.copyPicture', 'Copy as Picture', async () => { const c = currentChart(); if (!c) return; await copyChartPicture(c.chart.id); useUi.getState().set({ status: 'The picture is on the clipboard.' }) }),
    C('chart.savePicture', 'Save as Picture…', () => { const c = currentChart(); return c ? saveChartPicture(c.chart.id, shownName(c.chart)) : undefined }),
    C('chart.reset', 'Reset to Match Style', () => editChart('Reset to match style', (d, el) => resetElement(d, el))),
    C('chart.fill', 'Shape Fill', (arg) => editChart('Shape fill', (d, el) => setFill(d, el, arg === null ? { none: true, color: undefined } : arg === undefined ? null : { color: arg as ChartColor })), canFill),
    C('chart.outline', 'Shape Outline', (arg) => editChart('Shape outline', (d, el) => setLine(d, el, arg === null ? { none: true, color: undefined } : arg === undefined ? null : { color: arg as ChartColor })), canLine),
    C('chart.outlineWidth', 'Weight', (arg) => editChart('Outline weight', (d, el) => setLine(d, el, { width: Number(arg) })), canLine),
    C('chart.outlineDash', 'Dashes', (arg) => editChart('Outline dashes', (d, el) => setLine(d, el, { dash: arg as DashStyle })), canLine),
    C('chart.fieldButtons', 'Field Buttons', () => editChart('Field buttons', (d) => (d.pivot ? { pivot: { ...d.pivot, buttons: d.pivot.buttons === false ? undefined : false } } : null)), () => !!currentChart()?.chart.pivot)
  ])
}
const shownName = (c: ChartDef): string => c.title || c.altTitle || 'Chart'
