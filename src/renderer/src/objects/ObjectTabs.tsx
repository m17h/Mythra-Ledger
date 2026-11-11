/**
 * Ribbon pieces for drawing objects: Insert-tab groups (Illustrations, Charts, Sparklines) and
 * the contextual tabs shown while a chart / picture / sparkline is selected.
 */
import { useEffect } from 'react'
import {
  ArrowDownToLine, ArrowUpToLine, BringToFront, ChartArea, ChartBar, ChartColumn, ChartColumnStacked, ChartLine, ChartPie,
  ChartScatter, ChartSpline, Database, ImagePlus, LayoutGrid, Palette, Repeat2, SendToBack, Sparkles, Trash2, RotateCcw, Activity, ChartNoAxesColumn
} from 'lucide-react'
import type { ChartDef, ChartType } from '@core/model/types'
import { PALETTES } from '@core/charts/palette'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { run } from '../commands/registry'
import { RButton, RColor, RDropdown, RStack } from '../toolbar/controls'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { focusGrid } from '../grid/controller'
import { useObjects, selectedObject } from './state'
import { selectedSparklineGroups } from './objectActions'

const ins = (label: string, type: ChartType, stacked?: ChartDef['stacked']): MenuItem => ({ label, command: 'insert.chartType', arg: { type, stacked } })
const sep: MenuItem = { separator: true }

const columnMenu = (): MenuItem[] => [ins('Clustered Column', 'column', 'none'), ins('Stacked Column', 'column', 'stacked'), ins('100% Stacked Column', 'column', 'percent'), sep, ins('Clustered Bar', 'bar', 'none'), ins('Stacked Bar', 'bar', 'stacked'), ins('100% Stacked Bar', 'bar', 'percent'), sep, { label: 'More Column Charts…', command: 'insert.chart' }]
const lineMenu = (): MenuItem[] => [ins('Line', 'line', 'none'), ins('Stacked Line', 'line', 'stacked'), ins('100% Stacked Line', 'line', 'percent'), sep, ins('Area', 'area', 'none'), ins('Stacked Area', 'area', 'stacked'), ins('100% Stacked Area', 'area', 'percent'), sep, { label: 'More Line Charts…', command: 'insert.chart' }]
const pieMenu = (): MenuItem[] => [ins('Pie', 'pie'), ins('Doughnut', 'doughnut'), sep, { label: 'More Pie Charts…', command: 'insert.chart' }]
const scatterMenu = (): MenuItem[] => [ins('Scatter', 'scatter'), ins('Bubble', 'bubble'), sep, { label: 'More Scatter Charts…', command: 'insert.chart' }]
const otherMenu = (): MenuItem[] => [ins('Radar', 'radar'), ins('Stock (High-Low-Close)', 'stock'), ins('Combo (Column – Line)', 'combo'), sep, { label: 'All Charts…', command: 'insert.chart' }]

/** Insert tab: Illustrations, Charts, Sparklines. */
export function InsertObjectGroups(): React.JSX.Element {
  return (
    <>
      <RGroup label="Illustrations" icon={ImagePlus}>
        <RButton icon={ImagePlus} label="Pictures" command="insert.picture" large title="Insert a picture from this device" />
      </RGroup>
      <RGroup label="Charts" icon={ChartColumn}>
        <RButton icon={Sparkles} label="Recommended Charts" command="insert.chart" large title="Recommended Charts (Alt+F1 inserts the default chart)" />
        <RStack>
          <RDropdown icon={ChartColumn} label="Column or Bar Chart" items={columnMenu} />
          <RDropdown icon={ChartLine} label="Line or Area Chart" items={lineMenu} />
        </RStack>
        <RStack>
          <RDropdown icon={ChartPie} label="Pie or Doughnut Chart" items={pieMenu} />
          <RDropdown icon={ChartScatter} label="Scatter or Bubble Chart" items={scatterMenu} />
        </RStack>
        <RStack>
          <RDropdown icon={ChartArea} label="Other Charts" items={otherMenu} />
        </RStack>
      </RGroup>
      <RGroup label="Sparklines" icon={Activity} compact>
        <RStack>
          <RButton icon={ChartSpline} label="Line" command="insert.sparkline" arg="line" showLabel title="Line Sparkline" />
          <RButton icon={ChartNoAxesColumn} label="Column" command="insert.sparkline" arg="column" showLabel title="Column Sparkline" />
          <RButton icon={ChartColumnStacked} label="Win/Loss" command="insert.sparkline" arg="winLoss" showLabel title="Win/Loss Sparkline" />
        </RStack>
      </RGroup>
    </>
  )
}

function useSelectedChart(): ChartDef | null {
  useObjects((s) => s.selected)
  useDoc((s) => s.version)
  const s = selectedObject()
  return s && s.kind === 'chart' ? (s.obj as ChartDef) : null
}

const chk = (label: string, command: string, arg: unknown, checked: boolean): MenuItem => ({ label, command, arg, checked })

export function ChartDesignTab(): React.JSX.Element {
  const c = useSelectedChart()
  const legend = c?.legend
  const elements = (): MenuItem[] => [
    chk('Axis Titles', 'chart.axisTitles', undefined, !!(c?.xAxisTitle || c?.yAxisTitle)),
    { label: 'Chart Title', submenu: [chk('None', 'chart.title', 'none', c?.title === ''), chk('Above Chart', 'chart.title', 'above', c?.title !== '')] },
    chk('Data Labels', 'chart.dataLabels', undefined, !!c?.dataLabels),
    chk('Gridlines', 'chart.gridlines', undefined, c?.gridlines !== false),
    {
      label: 'Legend',
      submenu: (['none', 'right', 'top', 'left', 'bottom'] as const).map((p) => chk(p[0].toUpperCase() + p.slice(1), 'chart.legend', p, legend === p))
    }
  ]
  const colors = (): MenuItem[] => PALETTES.map((p) => chk(p.label, 'chart.palette', p.id, (c?.palette ?? 'office') === p.id))
  return (
    <>
      <RGroup label="Chart Layouts" icon={LayoutGrid}>
        <RDropdown icon={LayoutGrid} label="Add Chart Element" large items={elements} />
      </RGroup>
      <RGroup label="Chart Styles" icon={Palette}>
        <RDropdown icon={Palette} label="Change Colors" large items={colors} />
      </RGroup>
      <RGroup label="Data" icon={Database} compact>
        <RButton icon={Repeat2} label="Switch Row/Column" command="chart.switchRowCol" large />
        <RButton icon={Database} label="Select Data" command="chart.selectData" large />
      </RGroup>
      <RGroup label="Type" icon={ChartBar}>
        <RButton icon={ChartBar} label="Change Chart Type" command="chart.changeType" large />
      </RGroup>
      <ArrangeGroup />
    </>
  )
}

function ArrangeGroup(): React.JSX.Element {
  return (
    <RGroup label="Arrange" icon={BringToFront} compact>
      <RStack>
        <RButton icon={BringToFront} label="Bring Forward" command="object.order" arg="forward" showLabel />
        <RButton icon={SendToBack} label="Send Backward" command="object.order" arg="backward" showLabel />
      </RStack>
      <RStack>
        <RButton icon={ArrowUpToLine} label="Bring to Front" command="object.order" arg="front" showLabel />
        <RButton icon={ArrowDownToLine} label="Send to Back" command="object.order" arg="back" showLabel />
      </RStack>
      <RButton icon={Trash2} label="Delete" command="object.delete" large />
    </RGroup>
  )
}

export function PictureFormatTab(): React.JSX.Element {
  return (
    <>
      <RGroup label="Size" icon={RotateCcw}>
        <RButton icon={RotateCcw} label="Reset Picture Size" command="picture.resetSize" large />
      </RGroup>
      <ArrangeGroup />
    </>
  )
}

export function SparklineTab(): React.JSX.Element {
  useDoc((s) => s.version)
  useDoc((s) => s.selection)
  const g = selectedSparklineGroups()[0]
  const check = (label: string, key: 'highPoint' | 'lowPoint' | 'negativePoints' | 'firstPoint' | 'lastPoint' | 'markers') => (
    <label className="rb-check">
      <input type="checkbox" checked={!!g?.[key]} disabled={!g || (key === 'markers' && g.type !== 'line')} onChange={() => { run('sparkline.toggle', key); focusGrid() }} /> {label}
    </label>
  )
  return (
    <>
      <RGroup label="Type" icon={ChartSpline}>
        <RButton icon={ChartSpline} label="Line" command="sparkline.type" arg="line" active={g?.type === 'line'} large />
        <RButton icon={ChartNoAxesColumn} label="Column" command="sparkline.type" arg="column" active={g?.type === 'column'} large />
        <RButton icon={ChartColumnStacked} label="Win/Loss" command="sparkline.type" arg="winLoss" active={g?.type === 'winLoss'} large />
      </RGroup>
      <RGroup label="Show" icon={Activity}>
        <RStack>
          {check('High Point', 'highPoint')}
          {check('Low Point', 'lowPoint')}
          {check('Negative Points', 'negativePoints')}
        </RStack>
        <RStack>
          {check('First Point', 'firstPoint')}
          {check('Last Point', 'lastPoint')}
          {check('Markers', 'markers')}
        </RStack>
      </RGroup>
      <RGroup label="Style" icon={Palette}>
        <RStack>
          <RColor icon={ChartSpline} label="Sparkline Color" command="sparkline.color" initial="#376092" noneLabel="Automatic" />
          <RColor icon={Activity} label="Marker Color" command="sparkline.markerColor" initial="#D00000" noneLabel="Automatic" />
        </RStack>
      </RGroup>
      <RGroup label="Group" icon={Trash2} compact>
        <RDropdown icon={ChartLine} label="Axis" large items={() => [chk('Same for All Sparklines', 'sparkline.axis', 'group', g?.minAxis === 'group'), chk('Automatic for Each Sparkline', 'sparkline.axis', 'individual', g?.minAxis !== 'group')]} />
        <RDropdown icon={Trash2} label="Clear" large items={() => [{ label: 'Clear Selected Sparklines', command: 'sparkline.clear', arg: 'selected' }, { label: 'Clear Selected Sparkline Groups', command: 'sparkline.clear', arg: 'group' }]} />
      </RGroup>
    </>
  )
}

export type RibbonTabId = UiState['ribbonTab']

/** Body for a contextual tab id, or null when `tab` is not one of ours. */
export function ContextualTabBody({ tab }: { tab: RibbonTabId }): React.JSX.Element | null {
  if (tab === 'chartDesign') return <ChartDesignTab />
  if (tab === 'pictureFormat') return <PictureFormatTab />
  if (tab === 'sparkline') return <SparklineTab />
  return null
}

/** Contextual tab buttons (Chart Design / Picture Format / Sparkline) shown at the end of the tab row. */
export function ContextualTabs({ tab, collapsed }: { tab: RibbonTabId; collapsed: boolean }): React.JSX.Element | null {
  const selected = useObjects((s) => s.selected)
  const sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.selection)
  useDoc((s) => s.version)
  const kind = selected && selected.sheetId === sheetId && selectedObject() ? selected.kind : null
  const spark = !kind && selectedSparklineGroups().length > 0
  const tabs: [RibbonTabId, string][] = []
  if (kind === 'chart') tabs.push(['chartDesign', 'Chart Design'])
  if (kind === 'image') tabs.push(['pictureFormat', 'Picture Format'])
  if (spark) tabs.push(['sparkline', 'Sparkline'])
  const contextual = tab === 'chartDesign' || tab === 'pictureFormat' || tab === 'sparkline'
  const available = tabs.some(([id]) => id === tab)
  useEffect(() => {
    if (contextual && !available) useUi.getState().set({ ribbonTab: tab === 'sparkline' ? 'home' : 'insert' })
  }, [contextual, available, tab])
  if (!tabs.length) return null
  return (
    <>
      {tabs.map(([id, label]) => (
        <button
          key={id}
          role="tab"
          aria-selected={tab === id}
          className={`ribbon-tab contextual ${tab === id ? 'active' : ''}`}
          onClick={() => useUi.getState().set({ ribbonTab: id, ribbonCollapsed: false })}
          onDoubleClick={() => useUi.getState().set({ ribbonCollapsed: !collapsed })}
        >
          {label}
        </button>
      ))}
    </>
  )
}
