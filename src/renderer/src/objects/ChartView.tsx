/**
 * SVG rendering of a chart scene (see core/charts/scene.ts). Theme tokens map to CSS variables
 * (styles in objects.css), so charts follow light/dark mode without re-rendering.
 */
import { memo, useMemo } from 'react'
import type { ChartDef } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { resolveChartData, type ChartData } from '@core/charts/data'
import { buildScene, type Paint, type Shape } from '@core/charts/scene'
import { useDocValue } from '../host/useDocValue'
import { docQuery } from '../host/route'
import { hostFor } from '../host/current'

const EMPTY_DATA = { categories: [], series: [] } as unknown as ChartData

const TOKENS = new Set(['bg', 'text', 'muted', 'grid', 'axis', 'border'])
const paint = (p: Paint | undefined): string | undefined => (p === undefined ? undefined : TOKENS.has(p) ? `var(--chart-${p})` : p)

function ShapeEl({ s }: { s: Shape }): React.JSX.Element {
  switch (s.t) {
    case 'rect':
      return (
        <rect x={s.x} y={s.y} width={s.w} height={s.h} style={{ fill: paint(s.fill) ?? 'none', stroke: paint(s.stroke), strokeWidth: s.sw }}>
          {s.tip && <title>{s.tip}</title>}
        </rect>
      )
    case 'path':
      return (
        <path d={s.d} style={{ fill: paint(s.fill) ?? 'none', stroke: paint(s.stroke), strokeWidth: s.sw, strokeDasharray: s.dash, opacity: s.opacity, strokeLinejoin: 'round', strokeLinecap: s.fill ? undefined : 'round' }}>
          {s.tip && <title>{s.tip}</title>}
        </path>
      )
    case 'circle':
      return (
        <circle cx={s.cx} cy={s.cy} r={s.r} style={{ fill: paint(s.fill) ?? 'none', stroke: paint(s.stroke), strokeWidth: s.sw }}>
          {s.tip && <title>{s.tip}</title>}
        </circle>
      )
    case 'text': {
      // Manual baseline offsets: dominant-baseline support differs between engines.
      const dy = s.baseline === 'top' ? s.size * 0.8 : s.baseline === 'middle' ? s.size * 0.35 : -s.size * 0.22
      return (
        <text
          x={s.x}
          y={s.y}
          dy={dy}
          textAnchor={s.anchor}
          transform={s.rotate ? `rotate(${s.rotate} ${s.x} ${s.y})` : undefined}
          style={{ fill: paint(s.fill), fontSize: s.size, fontWeight: s.bold ? 600 : undefined }}
        >
          {s.text}
        </text>
      )
    }
  }
}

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
}

export const ChartView = memo(function ChartView(p: ChartViewProps): React.JSX.Element {
  // Series may reference cells far outside the cached tiles: resolved on the host when it runs.
  const { value: data } = useDocValue<ChartData>(
    () => p.data ?? (hostFor(p.wb) ? docQuery<ChartData>('chartData', { sheetId: p.sheetId, chart: p.chart }) : resolveChartData(p.wb, p.sheetId, p.chart)),
    [p.data, p.wb, p.sheetId, p.chart, p.version],
    EMPTY_DATA
  )
  const scene = useMemo(() => buildScene(p.chart, data, Math.max(40, p.width), Math.max(30, p.height)), [p.chart, data, p.width, p.height])
  return (
    <svg
      className="chart-svg"
      width={p.pxWidth ?? p.width}
      height={p.pxHeight ?? p.height}
      viewBox={`0 0 ${scene.width} ${scene.height}`}
      preserveAspectRatio="none"
      role="img"
      aria-label={p.chart.title || `${p.chart.type} chart`}
    >
      {scene.shapes.map((s, i) => (
        <ShapeEl key={i} s={s} />
      ))}
    </svg>
  )
})
