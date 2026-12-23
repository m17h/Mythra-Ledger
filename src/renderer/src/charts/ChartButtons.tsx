/** The buttons beside the selected chart: Chart Elements (+) and Chart Styles. */
import { useRef, useState } from 'react'
import { Brush, ChevronRight, Plus } from 'lucide-react'
import type { ChartDef } from '@core/model/types'
import { CHART_STYLES, styleOf } from '@core/charts/presets'
import { PALETTES } from '@core/charts/palette'
import { parseElement } from '@core/charts/edit'
import { openMenu } from '../menus/menus'
import { run } from '../commands/registry'
import { usePresence } from '../motion/presence'
import { FloatingLayer } from '../toolbar/controls'
import { editChart, openFormat } from './chartActions'
import { elementGroups } from './elementMenu'
import { shownChart, useCurrentChart } from './state'
import { StyleThumb } from './StyleThumb'

/** Series the selected element belongs to: elements are added to it alone. */
export const seriesOf = (element: string): number | undefined => { const e = parseElement(element); return ['series', 'point', 'labels', 'label', 'trend', 'error'].includes(e.kind) ? e.series : undefined }

export function ChartButtons(): React.JSX.Element | null {
  const cur = useCurrentChart()
  const [open, setOpen] = useState<'elements' | 'styles' | null>(null)
  const shown = usePresence(open !== null), last = useRef(open)
  if (open) last.current = open
  const ref = useRef<HTMLDivElement>(null)
  if (!cur) return null
  const button = (id: 'elements' | 'styles', label: string, icon: React.ReactNode) => (
    <button className={`chart-side-btn ${open === id ? 'active' : ''}`} aria-label={label} title={label} aria-haspopup="dialog" aria-expanded={open === id} onClick={() => setOpen(open === id ? null : id)}>{icon}</button>
  )
  return (
    <div className="chart-buttons" ref={ref} onPointerDown={(e) => e.stopPropagation()} onKeyDown={(e) => e.stopPropagation()}>
      {button('elements', 'Chart Elements', <Plus size={17} strokeWidth={2.5} />)}
      {button('styles', 'Chart Styles', <Brush size={15} />)}
      {shown.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(null)} closing={shown.closing} maxHeight={460} className="chart-pop">
          {last.current === 'elements' ? <Elements chart={cur.chart} element={cur.element} close={() => setOpen(null)} /> : <Styles chart={cur.chart} sheetId={cur.sheetId} />}
        </FloatingLayer>
      )}
    </div>
  )
}

function Elements({ chart, element, close }: { chart: ChartDef; element: string; close: () => void }): React.JSX.Element {
  const more = (el: string) => { close(); openFormat(el) }
  const groups = elementGroups(chart, shownChart(chart.id), seriesOf(element), editChart, more)
  return (
    <div role="dialog" aria-label="Chart Elements" className="chart-elements">
      <b>Chart Elements</b>
      {groups.map((g) => (
        <div key={g.id} className="chart-element-row">
          <label><input type="checkbox" checked={g.on} onChange={(e) => editChart(g.label, g.toggle(e.target.checked))} /> {g.label}</label>
          <button aria-label={`${g.label} options`} title={`${g.label} options`} aria-haspopup="menu" onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); openMenu(r.right + 4, r.top, g.items, e.currentTarget) }}><ChevronRight size={14} /></button>
        </div>
      ))}
    </div>
  )
}

function Styles({ chart, sheetId }: { chart: ChartDef; sheetId: string }): React.JSX.Element {
  return (
    <div role="dialog" aria-label="Chart Styles" className="chart-styles-pop">
      <b>Style</b>
      <div className="chart-style-grid">
        {CHART_STYLES.map((s) => <StyleThumb key={s.id} chart={chart} sheetId={sheetId} style={s} active={styleOf(chart) === s.id} w={132} h={80} />)}
      </div>
      <b>Color</b>
      {PALETTES.map((p) => (
        <button key={p.id} className={`chart-palette ${(chart.palette ?? 'office') === p.id ? 'active' : ''}`} title={p.label} aria-label={p.label} onClick={() => run('chart.palette', p.id)}>
          {p.colors.slice(0, 6).map((c) => <span key={c} style={{ background: c }} />)}
        </button>
      ))}
    </div>
  )
}
