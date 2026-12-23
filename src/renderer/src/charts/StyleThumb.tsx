/** A small picture of the selected chart in another style, layout or type. */
import { useMemo } from 'react'
import type { ChartDef } from '@core/model/types'
import type { ChartPatch } from '@core/charts/edit'
import { applyStyle, type ChartStyle } from '@core/charts/presets'
import { run } from '../commands/registry'
import { ChartView } from '../objects/LazyChartView'
import { useDoc } from '../state/doc'


export function Thumb({ chart, sheetId, patch, w, h }: { chart: ChartDef; sheetId: string; patch?: ChartPatch; w: number; h: number }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), version = useDoc((s) => s.version)
  const def = useMemo(() => (patch ? { ...chart, ...patch } : chart), [chart, patch])
  return <div className="chart-thumb" style={{ width: w, height: h }}><ChartView wb={wb} sheetId={sheetId} chart={def} width={w * 2.4} height={h * 2.4} pxWidth={w} pxHeight={h} version={version} /></div>
}

export function StyleThumb({ chart, sheetId, style, active, w, h }: { chart: ChartDef; sheetId: string; style: ChartStyle; active: boolean; w: number; h: number }): React.JSX.Element {
  const patch = useMemo(() => applyStyle(chart, style.id), [chart, style.id])
  return (
    <button className={`chart-style ${active ? 'active' : ''}`} title={style.label} aria-label={style.label} aria-pressed={active} onMouseDown={(e) => e.preventDefault()} onClick={() => run('chart.style', style.id)}>
      <Thumb chart={chart} sheetId={sheetId} patch={patch} w={w} h={h} />
    </button>
  )
}
