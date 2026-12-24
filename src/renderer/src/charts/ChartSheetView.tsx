/**
 * A sheet that is one chart. It lies over the grid (which stays mounted and keeps the focus): the
 * chart is always selected, keys go to it, and there are no cells. At 100 % the whole chart shows, as
 * large as the window allows up to its real size.
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { focusGrid } from '../grid/controller'
import { openMenu } from '../menus/menus'
import { selectionMenu } from '../objects/objectActions'
import { objectKeyDown } from '../objects/objectEdit'
import { useObjects } from '../objects/state'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { ChartButtons } from './ChartButtons'
import { ChartObject } from './ChartObject'
import { selectElement } from './state'
import { CHART_SHEET_H, CHART_SHEET_W } from '@core/charts/defaults'

export function ChartSheetView(): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook), sheetId = useDoc((s) => s.activeSheetId), version = useDoc((s) => s.version), selected = useObjects((s) => s.selected)
  const sheet = wb.getSheet(sheetId), chart = sheet?.props.chartSheet ? sheet.props.charts[0] : undefined, id = chart?.id
  useEffect(() => { if (id && selected?.id !== id) useObjects.getState().select({ sheetId, id, kind: 'chart' }) }, [id, sheetId, selected])
  useEffect(() => {
    if (!id) return
    const onKey = (e: KeyboardEvent) => {
      if (useUi.getState().editing || useUi.getState().dialog || useUi.getState().menu) return
      const t = e.target as HTMLElement | null
      if (t && t !== document.body && !t.classList?.contains('grid-focus-sink') && !t.classList?.contains('chart-sheet')) return
      objectKeyDown(e, sheetId)
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [id, sheetId])
  const root = useRef<HTMLDivElement>(null), [fit, setFit] = useState(1)
  useLayoutEffect(() => {
    const el = root.current
    if (!el) return
    const measure = () => setFit(Math.max(0.2, Math.min(1, (el.clientWidth - 76) / CHART_SHEET_W, (el.clientHeight - 32) / CHART_SHEET_H)))
    measure()
    const watch = new ResizeObserver(measure)
    watch.observe(el)
    return () => watch.disconnect()
  }, [id])
  if (!sheet?.props.chartSheet) return null
  if (!chart) return <div className="chart-sheet"><p className="chart-sheet-none">This chart sheet has no chart that can be shown.</p></div>
  const zoom = (sheet.props.zoom || 1) * fit, w = CHART_SHEET_W * zoom, h = CHART_SHEET_H * zoom
  return (
    <div ref={root} className="chart-sheet" role="group" aria-label={`Chart sheet — ${sheet.name}`} onPointerDown={() => { useUi.getState().set({ menu: null }); selectElement('area'); focusGrid() }}>
      <div className="chart-sheet-page objects-colors" style={{ width: w, height: h }} onPointerDown={(e) => { e.stopPropagation(); e.preventDefault(); useUi.getState().set({ menu: null }); focusGrid() }}
        onContextMenu={(e) => { e.preventDefault(); openMenu(e.clientX, e.clientY, selectionMenu(sheetId, chart.id)) }}>
        <ChartObject wb={wb} sheetId={sheetId} chart={chart} pxWidth={w} pxHeight={h} zoom={zoom} version={version} selected={selected?.id === chart.id} />
        <ChartButtons />
      </div>
    </div>
  )
}
