/**
 * What is selected inside the selected chart, the Format pane, and the pictures on screen (for hit
 * tests and element boxes). The chart itself is selected in objects/state.ts.
 */
import { create } from 'zustand'
import type { ChartData } from '@core/charts/data'
import { elementExists } from '@core/charts/edit'
import type { ChartScene } from '@core/charts/scene'
import type { ChartDef } from '@core/model/types'
import { selectedObject, useObjects } from '../objects/state'
import { useDoc } from '../state/doc'

interface ChartsUi {
  /** Selected element (ids of core/charts/edit.ts); 'area' = the chart as a whole. */
  element: string
  /** The Format pane is open (it shows while a chart is selected). */
  pane: boolean
  /** Title that is being typed in the chart. */
  typing: string | null
}
export const useCharts = create<ChartsUi>(() => ({ element: 'area', pane: false, typing: null }))
export const selectElement = (element: string): void => { if (useCharts.getState().element !== element) useCharts.setState({ element, typing: null }) }

/** The picture of each chart on screen. */
export interface ShownChart { scene: ChartScene; data: ChartData; chart: ChartDef }
const shown = new Map<string, ShownChart>()
export const shownChart = (id: string): ShownChart | undefined => shown.get(id)
export function setShownChart(id: string, s: ShownChart | null): void {
  if (s) shown.set(id, s)
  else shown.delete(id)
  useShown.setState((x) => ({ tick: x.tick + 1 }))
}
/** Changes when a chart was drawn again (its elements may be others). */
export const useShown = create<{ tick: number }>(() => ({ tick: 0 }))

/** The selected chart, its sheet and the element in it (an element that is gone counts as the chart). */
export function currentChart(): { sheetId: string; chart: ChartDef; element: string } | null {
  const s = selectedObject()
  if (!s || s.kind !== 'chart') return null
  const chart = s.obj as ChartDef, element = useCharts.getState().element
  return { sheetId: s.sheetId, chart, element: element === 'area' || elementExists(chart, element, shown.get(chart.id)?.scene) ? element : 'area' }
}
export function useCurrentChart(): ReturnType<typeof currentChart> {
  useObjects((s) => s.selected)
  useDoc((s) => s.version)
  useDoc((s) => s.activeSheetId)
  useCharts((s) => s.element)
  useShown((s) => s.tick)
  return currentChart()
}

let installed = false
/** Another chart starts with the whole chart selected. */
export function installChartTracking(): void {
  if (installed) return
  installed = true
  useObjects.subscribe((s, was) => { if (s.selected?.id !== was.selected?.id) useCharts.setState({ element: 'area', typing: null }) })
}
