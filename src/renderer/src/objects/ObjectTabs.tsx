/**
 * Ribbon pieces for drawing objects: Insert-tab groups (Illustrations, Charts, Sparklines) and
 * the contextual tabs shown while a chart / picture / sparkline is selected.
 */
import { useEffect } from 'react'
import {
  ArrowDownToLine, ArrowUpToLine, BringToFront, ChartArea, ChartColumn, ChartColumnBig, ChartColumnStacked, ChartLine, ChartNoAxesGantt, ChartPie,
  ChartScatter, ChartSpline, FileChartColumn, ImagePlus, Layers, Palette, SendToBack, Sparkles, SquareDashed, Trash2, RotateCcw, Activity, ChartNoAxesColumn
} from 'lucide-react'
import { variantById, VARIANTS, type VariantGroup } from '@core/charts/variants'
import { ChartDesignTab, ChartFormatTab, templateItems } from '../charts/ChartTabs'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { run } from '../commands/registry'
import { RButton, RColor, RDropdown, RStack } from '../toolbar/controls'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { focusGrid } from '../grid/controller'
import { useObjects, selectedObject } from './state'
import { selectedSparklineGroups } from './objectActions'

const ins = (id: string): MenuItem => ({ label: variantById(id)!.label, command: 'insert.chartType', arg: { variant: id } })
const sep: MenuItem = { separator: true }
const group = (...groups: VariantGroup[]): MenuItem[] => groups.flatMap((g, i) => [...(i ? [sep] : []), ...VARIANTS.filter((v) => v.group === g).map((v) => ins(v.id))])

const columnMenu = (): MenuItem[] => [...group('Column', 'Bar'), sep, { label: 'More Column Charts…', command: 'insert.chart' }]
const lineMenu = (): MenuItem[] => [...group('Line', 'Area'), sep, { label: 'More Line Charts…', command: 'insert.chart' }]
const pieMenu = (): MenuItem[] => [...group('Pie'), sep, { label: 'More Pie Charts…', command: 'insert.chart' }]
const scatterMenu = (): MenuItem[] => [...group('X Y (Scatter)'), sep, { label: 'More Scatter Charts…', command: 'insert.chart' }]
const hierarchyMenu = (): MenuItem[] => [...group('Hierarchy'), sep, { label: 'More Hierarchy Charts…', command: 'insert.chart' }]
const statisticMenu = (): MenuItem[] => [...group('Statistical'), sep, { label: 'More Statistical Charts…', command: 'insert.chart' }]
const flowMenu = (): MenuItem[] => [...group('Waterfall & Funnel', 'Stock', 'Surface', 'Radar'), sep, { label: 'All Charts…', command: 'insert.chart' }]
const comboMenu = (): MenuItem[] => {
  const templates = templateItems('insert.chartType', (id) => ({ template: id }))
  return [...group('Combo'), sep, ...(templates.length ? [{ label: 'Templates', submenu: templates }] : []), { label: 'Create Custom Combo Chart…', command: 'insert.chart' }]
}

/** Insert tab: Illustrations, Charts, Sparklines. */
export function InsertObjectGroups(): React.JSX.Element {
  return (
    <>
      <RGroup label="Illustrations" icon={ImagePlus}>
        <RButton icon={ImagePlus} label="Pictures" command="insert.picture" large title="Insert a picture from this device" />
      </RGroup>
      <RGroup label="Charts" icon={ChartColumn}>
        <RButton icon={Sparkles} label="Recommended Charts" command="insert.chart" large title="Recommended Charts (Alt+F1 inserts the first one)" />
        <RStack>
          <RDropdown icon={ChartColumn} label="Column or Bar Chart" items={columnMenu} />
          <RDropdown icon={ChartLine} label="Line or Area Chart" items={lineMenu} />
        </RStack>
        <RStack>
          <RDropdown icon={ChartPie} label="Pie or Doughnut Chart" items={pieMenu} />
          <RDropdown icon={ChartScatter} label="Scatter or Bubble Chart" items={scatterMenu} />
        </RStack>
        <RStack>
          <RDropdown icon={SquareDashed} label="Hierarchy Chart" items={hierarchyMenu} />
          <RDropdown icon={ChartNoAxesGantt} label="Statistic Chart" items={statisticMenu} />
        </RStack>
        <RStack>
          <RDropdown icon={ChartArea} label="Waterfall, Funnel, Stock, Surface or Radar Chart" items={flowMenu} />
          <RDropdown icon={Layers} label="Combo Chart" items={comboMenu} />
        </RStack>
        <RStack>
          <RButton icon={ChartColumnBig} label="PivotChart" command="insert.pivotChart" showLabel title="PivotChart: a chart of a PivotTable that follows its layout and filters" />
          <RButton icon={FileChartColumn} label="Chart Sheet" command="insert.chartSheet" showLabel title="Chart Sheet (F11): a chart of the selected data on a sheet of its own" />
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

const chk = (label: string, command: string, arg: unknown, checked: boolean): MenuItem => ({ label, command, arg, checked })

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
  if (tab === 'chartFormat') return <><ChartFormatTab /><ArrangeGroup /></>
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
  if (kind === 'chart') tabs.push(['chartDesign', 'Chart Design'], ['chartFormat', 'Format'])
  if (kind === 'image') tabs.push(['pictureFormat', 'Picture Format'])
  if (spark) tabs.push(['sparkline', 'Sparkline'])
  const contextual = tab === 'chartDesign' || tab === 'chartFormat' || tab === 'pictureFormat' || tab === 'sparkline'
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
