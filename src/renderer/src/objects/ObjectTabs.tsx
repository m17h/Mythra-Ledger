/**
 * Ribbon pieces for drawing objects: Insert-tab groups (Illustrations, Charts, Sparklines) and
 * the contextual tabs shown while a chart / picture / sparkline is selected.
 */
import { useEffect } from 'react'
import {
  ChartArea, ChartColumn, ChartColumnBig, ChartColumnStacked, ChartLine, ChartNoAxesGantt, ChartPie,
  ChartScatter, ChartSpline, FileChartColumn, ImagePlus, Layers, Palette, Sparkles, SquareDashed, SquareCheck, TextCursorInput, ToggleRight, Trash2, Activity, ChartNoAxesColumn
} from 'lucide-react'
import { CONTROL_NAMES } from '@core/shapes/controls'
import { variantById, VARIANTS, type VariantGroup } from '@core/charts/variants'
import { ChartDesignTab, ChartFormatTab, templateItems } from '../charts/ChartTabs'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { run } from '../commands/registry'
import { RButton, RColor, RDropdown, RStack } from '../toolbar/controls'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { focusGrid } from '../grid/controller'
import type { ShapeDef } from '@core/shapes/types'
import { FiltersGroup, SlicerTab } from '../slicers/SlicerTab'
import { ShapesButton, WordArtButton } from './ShapeGallery'
import { ArrangeGroup, PictureFormatTab, ShapeFormatTab } from './ShapeTabs'
import { selectedParts } from './objectEdit'
import { isComing, useObjects, selectedObjects } from './state'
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

const CONTROL_KINDS = ['button', 'comboBox', 'checkBox', 'spinner', 'listBox', 'optionButton', 'groupBox', 'label', 'scrollBar'] as const
const controlMenu = (): MenuItem[] => CONTROL_KINDS.map((k) => ({ label: k === 'comboBox' ? 'Combo Box' : k === 'spinner' ? 'Spin Button' : CONTROL_NAMES[k], command: 'insert.control', arg: k }))

/** Insert tab: Illustrations, Controls, Charts, Sparklines. */
export function InsertObjectGroups(): React.JSX.Element {
  return (
    <>
      <RGroup label="Illustrations" icon={ImagePlus}>
        <RDropdown icon={ImagePlus} label="Pictures" large title="Insert a picture from this device" items={() => [{ label: 'Place in Cell…', command: 'insert.pictureInCell' }, { label: 'Place over Cells…', command: 'insert.picture' }]} />
        <ShapesButton />
        <RStack>
          <RButton icon={TextCursorInput} label="Text Box" command="insert.textBox" showLabel title="Text Box: draw it on the sheet by dragging" />
          <WordArtButton />
        </RStack>
      </RGroup>
      <RGroup label="Controls" icon={SquareCheck} compact>
        <RButton icon={SquareCheck} label="Checkbox" command="insert.checkbox" large title="Show TRUE and FALSE as checkboxes in the selected cells" />
        <RDropdown icon={ToggleRight} label="Form Controls" large items={controlMenu} />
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
      <FiltersGroup />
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
  if (tab === 'chartFormat') return <><ChartFormatTab /><ArrangeGroup chart /></>
  if (tab === 'shapeFormat') return <ShapeFormatTab />
  if (tab === 'pictureFormat') return <PictureFormatTab />
  if (tab === 'sparkline') return <SparklineTab />
  if (tab === 'slicer' || tab === 'timeline') return <SlicerTab />
  return null
}

/** Contextual tab buttons (Chart Design / Shape Format / Picture Format / Sparkline) shown at the end of the tab row. */
export function ContextualTabs({ tab, collapsed }: { tab: RibbonTabId; collapsed: boolean }): React.JSX.Element | null {
  const selected = useObjects((s) => s.selected)
  const sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.selection)
  useDoc((s) => s.version)
  const refs = selected && selected.sheetId === sheetId ? selectedObjects()?.refs ?? [] : [], kind = refs.length > 0, parts = kind ? selectedParts() : []
  const spark = !kind && selectedSparklineGroups().length > 0
  const tabs: [RibbonTabId, string][] = []
  // A chart's own tabs need that chart alone; the others are about everything selected.
  if (refs.length === 1 && refs[0].kind === 'chart') tabs.push(['chartDesign', 'Chart Design'], ['chartFormat', 'Format'])
  else if (kind && refs.every((r) => r.kind === 'shape' && r.obj.slicer)) tabs.push((refs.at(-1)!.obj as ShapeDef).slicer!.level ? ['timeline', 'Timeline'] : ['slicer', 'Slicer'])
  else if (kind && (parts.some((r) => r.kind === 'shape') || refs.length > 1 || !parts.some((r) => r.kind === 'image'))) tabs.push(['shapeFormat', 'Shape Format'])
  if (parts.some((r) => r.kind === 'image')) tabs.push(['pictureFormat', 'Picture Format'])
  if (spark) tabs.push(['sparkline', 'Sparkline'])
  const contextual = tab === 'chartDesign' || tab === 'chartFormat' || tab === 'pictureFormat' || tab === 'shapeFormat' || tab === 'sparkline' || tab === 'slicer' || tab === 'timeline'
  const available = tabs.some(([id]) => id === tab)
  useEffect(() => {
    if (contextual && !available && !isComing(selected?.id)) useUi.getState().set({ ribbonTab: tab === 'sparkline' ? 'home' : 'insert' })
  }, [contextual, available, tab, selected])
  if (!tabs.length) return null
  return (
    <>
      {tabs.map(([id, label]) => (
        <button
          key={id}
          role="tab"
          aria-selected={tab === id}
          className={`ribbon-tab contextual ${tab === id ? 'active' : ''}`}
          onClick={(e) => { useUi.getState().set({ ribbonTab: id, ribbonCollapsed: false }); if (e.detail) focusGrid() /* a mouse click: keys stay with the object */ }}
          onDoubleClick={() => useUi.getState().set({ ribbonCollapsed: !collapsed })}
        >
          {label}
        </button>
      ))}
    </>
  )
}
