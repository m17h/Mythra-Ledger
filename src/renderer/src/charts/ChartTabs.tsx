/** Chart Design and Format: the ribbon tabs of the selected chart. */
import { useRef, useState } from 'react'
import { BarChart3, ChevronDown, ClipboardCopy, Database, FileChartColumn, LayoutGrid, LayoutTemplate, Move, PaintBucket, Palette, PanelRight, PenLine, RectangleEllipsis, Repeat2, Rows3, Save, SquareMousePointer, Undo2 } from 'lucide-react'
import { anchorRect, rectToAnchor } from '@core/charts/anchor'
import { chartColor, chartTheme } from '@core/charts/colors'
import { elementName, fillOf, lineOf, listElements } from '@core/charts/edit'
import { PALETTES } from '@core/charts/palette'
import { CHART_STYLES, chartLayouts, styleOf } from '@core/charts/presets'
import type { DashStyle } from '@core/charts/types'
import type { ChartDef } from '@core/model/types'
import { run } from '../commands/registry'
import { focusGrid, gridCtl } from '../grid/controller'
import { objectsCmd } from '../host/cmd'
import { usePresence } from '../motion/presence'
import { useDoc } from '../state/doc'
import type { MenuItem } from '../state/ui'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { FloatingLayer, RButton, RDropdown, RStack } from '../toolbar/controls'
import { editChart, openFormat } from './chartActions'
import { seriesOf } from './ChartButtons'
import { elementGroups } from './elementMenu'
import { ChartPalette } from './fields'
import { currentChart, selectElement, shownChart, useCharts, useCurrentChart } from './state'
import { StyleThumb } from './StyleThumb'
import { useTemplates } from './templates'

export const elementItems = (): MenuItem[] => {
  const c = currentChart()
  return c ? elementGroups(c.chart, shownChart(c.chart.id), seriesOf(c.element), editChart, openFormat).map((g) => ({ label: g.label, submenu: g.items })) : []
}
export const templateItems = (command: string, wrap: (id: string) => unknown = (id) => id): MenuItem[] => useTemplates.getState().list.map((t) => ({ label: t.name, command, arg: wrap(t.id) }))

export function ChartDesignTab(): React.JSX.Element {
  const cur = useCurrentChart(), c = cur?.chart
  const [all, setAll] = useState(false), shown = usePresence(all), gallery = useRef<HTMLDivElement>(null)
  const layouts = (): MenuItem[] => (c ? chartLayouts(c).map((l) => ({ label: l.label, command: 'chart.layout', arg: l.id })) : [])
  const colors = (): MenuItem[] => PALETTES.map((p) => ({ label: p.label, command: 'chart.palette', arg: p.id, checked: (c?.palette ?? 'office') === p.id }))
  const thumbs = (n: number, w: number, h: number) => (c && cur ? CHART_STYLES.slice(0, n).map((s) => <StyleThumb key={s.id} chart={c} sheetId={cur.sheetId} style={s} active={styleOf(c) === s.id} w={w} h={h} />) : null)
  return (
    <>
      <RGroup label="Chart Layouts" icon={LayoutGrid}>
        <RDropdown icon={LayoutGrid} label="Add Chart Element" large items={elementItems} />
        <RDropdown icon={LayoutTemplate} label="Quick Layout" large items={layouts} />
      </RGroup>
      <RGroup label="Chart Styles" icon={Palette}>
        <RDropdown icon={Palette} label="Change Colors" large items={colors} />
        <div className="chart-gallery" ref={gallery}>
          {thumbs(4, 92, 58)}
          <button className="chart-gallery-more" aria-label="More chart styles" title="More chart styles" aria-haspopup="dialog" aria-expanded={all} onMouseDown={(e) => e.preventDefault()} onClick={() => setAll(!all)}><ChevronDown size={12} /></button>
          {shown.mounted && <FloatingLayer anchor={gallery} onClose={() => setAll(false)} closing={shown.closing} maxHeight={420}><div className="chart-style-grid wide" role="dialog" aria-label="Chart Styles">{thumbs(CHART_STYLES.length, 132, 80)}</div></FloatingLayer>}
        </div>
      </RGroup>
      <RGroup label="Data" icon={Database} compact>
        <RButton icon={Repeat2} label="Switch Row/Column" command="chart.switchRowCol" large />
        <RButton icon={Database} label="Select Data" command="chart.selectData" large />
      </RGroup>
      <RGroup label="Type" icon={BarChart3} compact>
        <RButton icon={BarChart3} label="Change Chart Type" command="chart.changeType" large />
        <RButton icon={Save} label="Save as Template" command="chart.saveTemplate" large title="Save as Template: keep the type and formatting of this chart for others" />
      </RGroup>
      <RGroup label="Location" icon={Move} compact>
        <RButton icon={Move} label="Move Chart" command="chart.move" large title="Move Chart: to another sheet or a sheet of its own" />
        <RButton icon={ClipboardCopy} label="Copy as Picture" command="chart.copyPicture" large />
      </RGroup>
      {c?.pivot && (
        <RGroup label="PivotChart" icon={Rows3} compact>
          <RButton icon={RectangleEllipsis} label="Field Buttons" command="chart.fieldButtons" active={c.pivot.buttons !== false} large title="Show or hide the field buttons on the chart" />
        </RGroup>
      )}
    </>
  )
}

const WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6]
const DASHES: [DashStyle, string][] = [['solid', 'Solid'], ['sysDot', 'Round Dot'], ['sysDash', 'Square Dot'], ['dash', 'Dash'], ['dashDot', 'Dash Dot'], ['lgDash', 'Long Dash'], ['lgDashDot', 'Long Dash Dot'], ['lgDashDotDot', 'Long Dash Dot Dot']]

export function ChartFormatTab(): React.JSX.Element {
  const cur = useCurrentChart(), pane = useCharts((s) => s.pane), c = cur?.chart, el = cur?.element ?? 'area', shown = c && shownChart(c.id)
  const list = c ? listElements(c, shown?.scene) : [], theme = chartTheme(useDoc((s) => s.workbook))
  const fill = c && fillOf(c, el), line = c && lineOf(c, el)
  return (
    <>
      <RGroup label="Current Selection" icon={SquareMousePointer}>
        <RStack>
          <select className="chart-element-box" aria-label="Chart Elements" title="Chart Elements" value={el} disabled={!c} onChange={(e) => { selectElement(e.target.value); focusGrid() }}>
            {c && [...list, ...(list.includes(el) ? [] : [el])].map((id) => <option key={id} value={id}>{elementName(c, id, shown?.data)}</option>)}
          </select>
          <RButton icon={PanelRight} label="Format Selection" command="chart.formatPane" active={pane} showLabel title="Format Selection (Ctrl+1): options of the selected element, at the side" />
          <RButton icon={Undo2} label="Reset to Match Style" command="chart.reset" showLabel title="Reset to Match Style: take the formatting off the selected element" />
        </RStack>
      </RGroup>
      <RGroup label="Shape Styles" icon={PaintBucket}>
        <RStack>
          <Colors icon={PaintBucket} label="Shape Fill" command="chart.fill" value={fill?.none ? undefined : fill?.color && chartColor(fill.color, theme)} disabled={!fill} noneLabel="No Fill" />
          <Colors icon={PenLine} label="Shape Outline" command="chart.outline" value={line?.none ? undefined : line?.color && chartColor(line.color, theme)} disabled={!line} noneLabel="No Outline" />
          <RDropdown label="Weight and Dashes" showLabel items={() => [...WEIGHTS.map((w) => ({ label: `${w} pt`, command: 'chart.outlineWidth', arg: w, checked: line?.width === w })), { separator: true }, ...DASHES.map(([d, label]) => ({ label, command: 'chart.outlineDash', arg: d, checked: (line?.dash ?? 'solid') === d }))]} />
        </RStack>
      </RGroup>
      <Size chart={c} sheetId={cur?.sheetId} />
      <RGroup label="Picture" icon={FileChartColumn} compact>
        <RStack>
          <RButton icon={ClipboardCopy} label="Copy as Picture" command="chart.copyPicture" showLabel />
          <RButton icon={FileChartColumn} label="Save as Picture" command="chart.savePicture" showLabel />
        </RStack>
      </RGroup>
    </>
  )
}

function Colors({ icon: I, label, command, value, disabled, noneLabel }: { icon: typeof PaintBucket; label: string; command: string; value: string | undefined; disabled: boolean; noneLabel: string }): React.JSX.Element {
  const [open, setOpen] = useState(false), shown = usePresence(open), ref = useRef<HTMLButtonElement>(null)
  return (
    <>
      <button ref={ref} className="rb-btn rb-dropdown" disabled={disabled} aria-label={label} aria-haspopup="dialog" aria-expanded={open} title={label} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen(!open)}>
        <span className="rb-icon-wrap"><I size={14} strokeWidth={1.75} /><span className="rb-color-bar" style={{ background: value ?? 'transparent' }} /></span>
        <span className="rb-label">{label}</span><ChevronDown size={10} className="rb-caret" />
      </button>
      {shown.mounted && <FloatingLayer anchor={ref} onClose={() => setOpen(false)} maxHeight={580} closing={shown.closing}><ChartPalette auto none noneLabel={noneLabel} onPick={(c) => { setOpen(false); run(command, c); focusGrid() }} /></FloatingLayer>}
    </>
  )
}

/** Height and width in pixels at 100 % zoom, as the picture is drawn. */
function Size({ chart, sheetId }: { chart: ChartDef | undefined; sheetId: string | undefined }): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook), g = gridCtl.current?.viewport()?.geom
  if (!chart || !sheetId || !g || wb.getSheet(sheetId)?.props.chartSheet) return null
  const r = anchorRect(chart.anchor, g.cols, g.rows, g.zoom), w = Math.round(r.w / g.zoom), h = Math.round(r.h / g.zoom)
  const set = (nw: number, nh: number) => objectsCmd.setObjectAnchors(wb, sheetId, new Map([[chart.id, rectToAnchor({ x: r.x, y: r.y, w: nw * g.zoom, h: nh * g.zoom }, g.cols, g.rows, g.zoom)]]), { label: 'Resize object' })
  const field = (label: string, value: number, commit: (v: number) => void) => (
    <label className="chart-size">{label}
      <input key={value} aria-label={`Chart ${label.toLowerCase()}`} defaultValue={value} onBlur={(e) => { const v = Math.round(Number(e.currentTarget.value)); if (Number.isFinite(v) && v >= 40 && v <= 8000 && v !== value) commit(v); else e.currentTarget.value = String(value) }}
        onKeyDown={(e) => { if (e.key === 'Enter') { e.currentTarget.blur(); focusGrid() } else if (e.key === 'Escape') { e.currentTarget.value = String(value); focusGrid() } }} /> px
    </label>
  )
  return <RGroup label="Size" icon={Move}><RStack>{field('Height', h, (v) => set(w, v))}{field('Width', w, (v) => set(v, h))}</RStack></RGroup>
}
