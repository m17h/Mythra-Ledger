/**
 * SVG rendering of a chart scene (see core/charts/scene.ts). One writer makes the
 * SVG for screen, print and pictures (core/charts/svg.ts). Theme tokens map to CSS variables here
 * (styles in objects.css), so charts follow light/dark mode without re-rendering.
 */
import { memo, useLayoutEffect, useMemo, useRef } from 'react'
import type { ChartDef } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { resolveChartData, type ChartData } from '@core/charts/data'
import { buildScene, type ChartScene } from '@core/charts/scene'
import { shapesSvg } from '@core/charts/svg'
import { useDocValue } from '../host/useDocValue'
import { docQuery } from '../host/route'
import { hostFor } from '../host/current'

const EMPTY_DATA = { categories: [], series: [] } as unknown as ChartData

export interface ChartViewProps {
  wb: Workbook
  sheetId: string
  chart: ChartDef
  /** Unzoomed chart size (scene coordinates). */
  width: number
  height: number
  /** Rendered size in CSS px (chart size × zoom). */
  pxWidth?: number
  pxHeight?: number
  /** Document version; recomputes the live data when it changes. */
  version: number
  /** Pre-resolved data (Insert Chart previews). */
  data?: ChartData
  /** Called with every new picture (selection and tooltips need to know what is where). */
  onScene?: (scene: ChartScene, data: ChartData) => void
}

export const ChartView = memo(function ChartView(p: ChartViewProps): React.JSX.Element {
  // Series may reference cells far outside the cached tiles: resolved on the host when it runs.
  const { value: data } = useDocValue<ChartData>(
    () => p.data ?? (hostFor(p.wb) ? docQuery<ChartData>('chartData', { sheetId: p.sheetId, chart: p.chart }) : resolveChartData(p.wb, p.sheetId, p.chart)),
    [p.data, p.wb, p.sheetId, p.chart, p.version],
    EMPTY_DATA
  )
  const scene = useMemo(() => buildScene(p.chart, data, Math.max(40, p.width), Math.max(30, p.height)), [p.chart, data, p.width, p.height])
  const tell = useRef(p.onScene)
  tell.current = p.onScene
  useLayoutEffect(() => tell.current?.(scene, data), [scene]) // eslint-disable-line react-hooks/exhaustive-deps
  const inner = useMemo(() => ({ __html: shapesSvg(scene, true) }), [scene])
  return (
    <svg
      className="chart-svg"
      width={p.pxWidth ?? p.width}
      height={p.pxHeight ?? p.height}
      viewBox={`0 0 ${scene.width} ${scene.height}`}
      preserveAspectRatio="none"
      role="img"
      aria-label={p.chart.title || `${p.chart.type} chart`}
      dangerouslySetInnerHTML={inner}
    />
  )
})
