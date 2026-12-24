/**
 * Ribbon pieces for data analysis: Insert › PivotTable, Data › Refresh All / Flash Fill /
 * What-If Analysis, and the PivotTable Analyze and Design contextual tabs (shown while a pivot cell
 * is active).
 */
import { useEffect, useMemo, useState } from 'react'
import {
  ArrowLeftRight, Brain, CalendarClock, CalendarRange, ChartNoAxesCombined, ChartSpline, Columns3, Database, DatabaseZap, Eraser, Files, Filter, FileText, Globe, Grid2x2, Group, Heading, LayoutList, Link2, ListMinus, ListPlus, ListTree, MousePointerClick, Move, Palette,
  RefreshCw, Rows3, Settings2, Sigma, SquareFunction, SquarePen, SquarePlus, Table2, TableProperties, Target, Ungroup, Zap
} from 'lucide-react'
import { PIVOT_STYLE_GROUPS, pivotCellStyle, pivotStyle, pivotStyleLabel } from '@core/pivot/styles'
import { customStyleGroup } from '@core/model/tableStyles'
import type { PivotDef, PivotStyleOptions } from '@core/pivot/types'
import { useActivePivot } from './pivotCalls'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { RButton, RDropdown, RSplit, RStack } from '../toolbar/controls'
import { getDataMenu } from '../data/getDataMenu'
import { useQueries } from '../data/queries'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { useAnalysis } from './analysisActions'
import { run } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { GalleryButton, StylePicture } from '../tables/TableTab'

type TabId = UiState['ribbonTab']

/** Insert › Tables: PivotTable. */
export function PivotTableButton(): React.JSX.Element {
  return <RButton icon={Table2} label="PivotTable" command="insert.pivotTable" large title="PivotTable: summarize data in a table you can rearrange" />
}

/** Data › Get & Transform Data. */
export function GetDataGroup(): React.JSX.Element {
  return (
    <RGroup label="Get & Transform Data" icon={DatabaseZap}>
      <RDropdown icon={DatabaseZap} label="Get Data" large items={getDataMenu} title="Get Data: load a file, folder, web address, database or table, clean it up, and refresh it whenever it changes" />
      <RStack>
        <RButton icon={FileText} label="From Text/CSV" command="data.fromText" showLabel />
        <RButton icon={Globe} label="From Web" command="data.fromWeb" showLabel />
        <RButton icon={TableProperties} label="From Table/Range" command="data.fromTable" showLabel />
      </RStack>
    </RGroup>
  )
}

/** Data › Queries & Connections: Refresh All, the pane, links. */
export function QueriesGroup(): React.JSX.Element {
  const pane = useQueries((s) => s.pane)
  return (
    <RGroup label="Queries & Connections" icon={RefreshCw}>
      <RSplit icon={RefreshCw} label="Refresh All" command="data.refreshAll" large items={(): MenuItem[] => [{ label: 'Refresh All', command: 'data.refreshAll', shortcut: 'Mod+Alt+F5' }, { label: 'Refresh', command: 'data.refresh', shortcut: 'Alt+F5' }, { label: 'Cancel Refresh', command: 'data.cancelRefresh' }, { separator: true }, { label: 'Query Properties…', command: 'data.queryProperties' }]} />
      <RStack>
        <RButton icon={Database} label="Queries & Connections" command="data.queries" active={pane} showLabel title="Queries & Connections: what is loaded from outside, when, and from where" />
        <RButton icon={Link2} label="Workbook Links" command="data.editLinks" showLabel title="Workbook Links: other workbooks that formulas refer to; update, change or break them" />
      </RStack>
    </RGroup>
  )
}

/** Data › Data Tools: Flash Fill. */
export function FlashFillButton(): React.JSX.Element {
  return <RButton icon={Zap} label="Flash Fill" command="data.flashFill" large title="Flash Fill (Ctrl+E): fill the column from the pattern in your examples" />
}

/** Data › Forecast: What-If Analysis and Forecast Sheet. */
export function ForecastGroup(): React.JSX.Element {
  return (
    <RGroup label="Forecast" icon={Target}>
      <RDropdown icon={Target} label="What-If Analysis" large items={(): MenuItem[] => [{ label: 'Scenario Manager…', command: 'data.scenarios' }, { label: 'Goal Seek…', command: 'data.goalSeek' }, { label: 'Data Table…', command: 'data.dataTable' }]} />
      <RButton icon={ChartSpline} label="Forecast Sheet" command="data.forecastSheet" large title="Forecast Sheet: a new sheet that carries a series of values on into the future" />
    </RGroup>
  )
}

/** Data › Analyze: Data Analysis and Solver. */
export function AnalyzeGroup(): React.JSX.Element {
  return (
    <RGroup label="Analyze" icon={ChartNoAxesCombined}>
      <RStack>
        <RButton icon={ChartNoAxesCombined} label="Data Analysis" command="data.analysis" showLabel title="Data Analysis: statistics, regression, tests, histograms and more" />
        <RButton icon={Brain} label="Solver" command="data.solver" showLabel title="Solver: find the best value for a formula by changing other cells" />
        <RButton icon={Zap} label="Quick Analysis" command="data.quickAnalysis" showLabel title="Quick Analysis (Ctrl+Q): formats, charts and totals for the selection" />
      </RStack>
    </RGroup>
  )
}

/** Which totals show, in the words of the Grand Totals menu. */
const grandTotals = (p: PivotDef | undefined) => {
  const [rg, cg] = [p?.rowGrandTotals !== false, p?.colGrandTotals !== false]
  return rg && cg ? 'both' : rg ? 'columns' : cg ? 'rows' : 'off'
}
const item = (label: string, command: string, arg?: unknown, checked?: boolean): MenuItem => ({ label, command, arg, checked })
const sep: MenuItem = { separator: true }

function PivotNameBox({ pivot }: { pivot: PivotDef }): React.JSX.Element {
  const [text, setText] = useState(pivot.name)
  useEffect(() => setText(pivot.name), [pivot.id, pivot.name])
  const commit = () => { if (text.trim() && text.trim() !== pivot.name) run('pivot.rename', text.trim()); else setText(pivot.name) }
  return (
    <input
      className="tbl-name"
      aria-label="PivotTable Name"
      title="PivotTable Name"
      value={text}
      readOnly={!!pivot.readOnly}
      spellCheck={false}
      onChange={(e) => setText(e.target.value)}
      onFocus={(e) => e.currentTarget.select()}
      onBlur={() => setText(pivot.name)}
      onKeyDown={(e) => {
        if (e.key === 'Enter') { e.preventDefault(); commit(); focusGrid() }
        else if (e.key === 'Escape') { setText(pivot.name); focusGrid() }
        e.stopPropagation()
      }}
    />
  )
}

export function PivotAnalyzeTab(): React.JSX.Element | null {
  const p = useActivePivot()?.pivot
  const hidden = useAnalysis((s) => s.fieldListHidden)
  if (!p) return null
  return (
    <>
      <RGroup label="PivotTable" icon={Table2}>
        <RStack>
          <span className="tbl-name-label">PivotTable Name:</span>
          <PivotNameBox pivot={p} />
          <RButton icon={Settings2} label="Options" command="pivot.options" showLabel title="PivotTable Options" />
        </RStack>
      </RGroup>
      <RGroup label="Active Field" icon={SquarePen}>
        <RStack>
          <RButton icon={SquarePen} label="Field Settings" command="pivot.fieldSettings" showLabel />
          <RButton icon={ListPlus} label="Expand Field" command="pivot.expandField" arg={true} showLabel title="Expand Field: show the details of every item of the active field" />
          <RButton icon={ListMinus} label="Collapse Field" command="pivot.expandField" arg={false} showLabel title="Collapse Field: hide the details of every item of the active field" />
        </RStack>
      </RGroup>
      <RGroup label="Group" icon={Group}>
        <RStack>
          <RButton icon={Group} label="Group Selection" command="pivot.group" showLabel title="Group Selection (Shift+Alt+Right)" />
          <RButton icon={Ungroup} label="Ungroup" command="pivot.ungroup" showLabel title="Ungroup (Shift+Alt+Left)" />
          <RButton icon={CalendarRange} label="Group Field" command="pivot.groupField" showLabel title="Group Field: group dates or numbers" />
        </RStack>
      </RGroup>
      <RGroup label="Filter" icon={Filter}>
        <RStack>
          <RButton icon={Filter} label="Insert Slicer" command="insert.slicer" showLabel title="Insert Slicer: buttons that filter this PivotTable" />
          <RButton icon={CalendarClock} label="Insert Timeline" command="insert.timeline" showLabel title="Insert Timeline: filter dates by dragging over a time line" />
          <RButton icon={Link2} label="Filter Connections" command="pivot.connections" showLabel title="Filter Connections: which slicers and timelines filter this PivotTable" />
        </RStack>
      </RGroup>
      <RGroup label="Data" icon={Database}>
        <RButton icon={RefreshCw} label="Refresh" command="pivot.refresh" large title="Refresh (Alt+F5)" />
        <RStack>
          <RButton icon={ArrowLeftRight} label="Change Data Source" command="pivot.changeSource" showLabel />
          <label className="rb-check" title="Recalculate this PivotTable whenever its source data changes">
            <input type="checkbox" checked={!!p.autoRefresh} disabled={!!p.readOnly} onChange={() => { run('pivot.autoRefresh'); focusGrid() }} /> Refresh on change
          </label>
        </RStack>
      </RGroup>
      <RGroup label="Actions" icon={MousePointerClick}>
        <RDropdown icon={Eraser} label="Clear" large items={() => [item('Clear All', 'pivot.clearAll'), item('Clear Filters', 'pivot.clearFilters'), sep, item('Delete PivotTable', 'pivot.delete')]} />
        <RStack>
          <RButton icon={MousePointerClick} label="Select" command="pivot.select" showLabel title="Select Entire PivotTable" />
          <RButton icon={Move} label="Move PivotTable" command="pivot.move" showLabel />
          <RButton icon={Files} label="Filter Pages" command="pivot.pages" showLabel title="Show Report Filter Pages: one sheet per item of a report filter" />
        </RStack>
      </RGroup>
      <RGroup label="Calculations" icon={SquareFunction}>
        <RDropdown icon={SquareFunction} label="Fields & Items" large items={() => [item('Calculated Field…', 'pivot.calcField'), item('Calculated Item…', 'pivot.calcItem'), sep, item('List Formulas', 'pivot.listFormulas')]} />
      </RGroup>
      <RGroup label="Show" icon={ListTree}>
        <RStack>
          <RButton icon={ListTree} label="Field List" command="pivot.fieldList" active={!hidden} showLabel />
          <RButton icon={SquarePlus} label="+/- Buttons" command="pivot.buttons" active={p.options?.showButtons !== false} showLabel title="Show or hide the expand and collapse buttons" />
          <RButton icon={Heading} label="Field Headers" command="pivot.headers" active={p.options?.showHeaders !== false} showLabel title="Show or hide the field captions and their filter buttons" />
        </RStack>
      </RGroup>
    </>
  )
}

type StyleLook = Pick<PivotDef, 'styleOptions'>
/** A small report every style is shown on: a header, two groups with items, a grand total. */
const sample = (o: StyleLook): Parameters<typeof pivotCellStyle>[1] => ({
  location: { row: 0, col: 0 },
  rows: [{ field: 'a' }, { field: 'b' }],
  styleOptions: o.styleOptions,
  report: { filterRows: 0, filterCells: [], filterCols: 0, headerRows: 1, labelCols: 1, levelCols: [0, 0], rows: 'g00i11i11g00i11i11t00', cols: 'i00i00i00t00', rowLevels: [0, 1], colLevels: [0] }
})

export function PivotStyleThumb({ name, look }: { name: string; look: StyleLook }): React.JSX.Element {
  const colors = useDoc((s) => s.workbook.theme.colors), custom = useDoc((s) => s.workbook.props.tableStyles)
  const cells = useMemo(() => {
    const els = pivotStyle(name, colors, custom)
    const def = sample(look)
    return Array.from({ length: 40 }, (_, i) => (els ? pivotCellStyle(els, def, Math.floor(i / 5), i % 5) : null))
  }, [name, look.styleOptions, colors, custom])
  return <StylePicture cells={cells} />
}

function PivotStyleGallery({ pivot }: { pivot: PivotDef }): React.JSX.Element {
  const custom = useDoc((s) => s.workbook.props.tableStyles)
  const groups = useMemo(() => [...customStyleGroup(custom, 'pivot'), ...PIVOT_STYLE_GROUPS], [custom])
  const names = useMemo(() => {
    const g = groups.find((x) => x.names.includes(pivot.style ?? '')) ?? PIVOT_STYLE_GROUPS[0]
    const from = Math.floor(Math.max(0, g.names.indexOf(pivot.style ?? '')) / 7) * 7
    return g.names.slice(from, from + 7)
  }, [pivot.style, groups])
  const pick = (n: string | null) => { run('pivot.style', n ?? ''); focusGrid() }
  const thumb = (n: string) => <PivotStyleThumb name={n} look={pivot} />
  return (
    <>
      <div className="ts-quick" role="group" aria-label="PivotTable styles">
        {names.map((n) => (
          <button key={n} disabled={!!pivot.readOnly} className={`ts-item ${n === pivot.style ? 'active' : ''}`} title={pivotStyleLabel(n)} aria-label={pivotStyleLabel(n)} aria-pressed={n === pivot.style} onMouseDown={(e) => e.preventDefault()} onClick={() => pick(n)}>{thumb(n)}</button>
        ))}
      </div>
      <GalleryButton label="More Styles" title="PivotTable styles" large disabled={!!pivot.readOnly} groups={groups} current={pivot.style ?? ''} nameOf={pivotStyleLabel} thumb={thumb} clear="Clear (no PivotTable style)" onPick={pick} />
    </>
  )
}

export function PivotDesignTab(): React.JSX.Element | null {
  const p = useActivePivot()?.pivot
  if (!p) return null
  const layout = p.layout ?? 'compact'
  const subtotals = p.subtotals ?? (layout === 'tabular' ? 'bottom' : 'top')
  const grand = grandTotals(p)
  const o = p.styleOptions ?? {}
  const check = (label: string, key: keyof PivotStyleOptions, on: boolean) => (
    <label className="rb-check">
      <input type="checkbox" checked={on} disabled={!!p.readOnly} onChange={() => { run('pivot.styleOption', key); focusGrid() }} /> {label}
    </label>
  )
  return (
    <>
      <RGroup label="Layout" icon={LayoutList}>
        <RDropdown icon={Sigma} label="Subtotals" large items={() => [item('Do Not Show Subtotals', 'pivot.subtotals', 'none', subtotals === 'none'), item('Show all Subtotals at Bottom of Group', 'pivot.subtotals', 'bottom', subtotals === 'bottom'), item('Show all Subtotals at Top of Group', 'pivot.subtotals', 'top', subtotals === 'top')]} />
        <RDropdown icon={Grid2x2} label="Grand Totals" large items={() => [item('Off for Rows and Columns', 'pivot.grandTotals', 'off', grand === 'off'), item('On for Rows and Columns', 'pivot.grandTotals', 'both', grand === 'both'), item('On for Rows Only', 'pivot.grandTotals', 'rows', grand === 'rows'), item('On for Columns Only', 'pivot.grandTotals', 'columns', grand === 'columns')]} />
        <RDropdown icon={LayoutList} label="Report Layout" large items={() => [item('Show in Compact Form', 'pivot.layout', 'compact', layout === 'compact'), item('Show in Outline Form', 'pivot.layout', 'outline', layout === 'outline'), item('Show in Tabular Form', 'pivot.layout', 'tabular', layout === 'tabular'), sep, item('Repeat All Item Labels', 'pivot.repeatLabels', true), item('Do Not Repeat Item Labels', 'pivot.repeatLabels', false)]} />
        <RDropdown icon={Rows3} label="Blank Rows" large items={() => [item('Insert Blank Line after Each Item', 'pivot.blankRows', true), item('Remove Blank Line after Each Item', 'pivot.blankRows', false)]} />
      </RGroup>
      <RGroup label="PivotTable Style Options" icon={Columns3}>
        <RStack>
          {check('Row Headers', 'rowHeaders', o.rowHeaders !== false)}
          {check('Column Headers', 'colHeaders', o.colHeaders !== false)}
        </RStack>
        <RStack>
          {check('Banded Rows', 'rowStripes', !!o.rowStripes)}
          {check('Banded Columns', 'colStripes', !!o.colStripes)}
        </RStack>
      </RGroup>
      <RGroup label="PivotTable Styles" icon={Palette}>
        <PivotStyleGallery pivot={p} />
      </RGroup>
    </>
  )
}

/** Body for the contextual tabs, or null when `tab` is not ours. */
export function PivotTabBody({ tab }: { tab: TabId }): React.JSX.Element | null {
  return tab === 'pivotAnalyze' ? <PivotAnalyzeTab /> : tab === 'pivotDesign' ? <PivotDesignTab /> : null
}

/** "PivotTable Analyze" and "Design" at the end of the tab row while a pivot cell is active. */
export function PivotContextualTab({ tab, collapsed }: { tab: TabId; collapsed: boolean }): React.JSX.Element | null {
  const p = useActivePivot()?.pivot
  const ours = tab === 'pivotAnalyze' || tab === 'pivotDesign'
  useEffect(() => {
    if (ours && !p) useUi.getState().set({ ribbonTab: 'insert' })
  }, [ours, p])
  if (!p) return null
  return (
    <>
      {([['pivotAnalyze', 'PivotTable Analyze'], ['pivotDesign', 'Design']] as const).map(([id, label]) => (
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
