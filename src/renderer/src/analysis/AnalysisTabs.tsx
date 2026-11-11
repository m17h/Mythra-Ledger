/**
 * Ribbon pieces for data analysis: Insert › PivotTable, Data › Refresh All / Flash Fill /
 * What-If Analysis, and the PivotTable Analyze contextual tab (shown while a pivot cell is active).
 */
import { useEffect } from 'react'
import {
  ArrowLeftRight, Database, Grid2x2, LayoutList, ListTree, MousePointerClick, RefreshCw, Sigma, Table2, Target, Trash2, Wand2, Zap
} from 'lucide-react'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { RButton, RDropdown, RStack } from '../toolbar/controls'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { useAnalysis } from './analysisActions'
import { run } from '../commands/registry'

type TabId = UiState['ribbonTab']

/** Insert › Tables: PivotTable. */
export function PivotTableButton(): React.JSX.Element {
  return <RButton icon={Table2} label="PivotTable" command="insert.pivotTable" large title="PivotTable: summarize data in a table you can rearrange" />
}

/** Data › Queries & Connections: Refresh All. */
export function QueriesGroup(): React.JSX.Element {
  return (
    <RGroup label="Queries & Connections" icon={RefreshCw}>
      <RButton icon={RefreshCw} label="Refresh All" command="data.refreshAll" large title="Refresh All (Ctrl+Alt+F5): update every PivotTable in the workbook" />
    </RGroup>
  )
}

/** Data › Data Tools: Flash Fill. */
export function FlashFillButton(): React.JSX.Element {
  return <RButton icon={Zap} label="Flash Fill" command="data.flashFill" large title="Flash Fill (Ctrl+E): fill the column from the pattern in your examples" />
}

/** Data › Forecast: What-If Analysis. */
export function ForecastGroup(): React.JSX.Element {
  return (
    <RGroup label="Forecast" icon={Target}>
      <RDropdown icon={Target} label="What-If Analysis" large items={(): MenuItem[] => [{ label: 'Goal Seek…', command: 'data.goalSeek' }]} />
    </RGroup>
  )
}

function useActivePivot() {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  useDoc((s) => s.version)
  return cmd.pivotAt(wb, sheetId, sel.active.row, sel.active.col)
}

export function PivotAnalyzeTab(): React.JSX.Element {
  const p = useActivePivot()
  const hidden = useAnalysis((s) => s.fieldListHidden)
  const layout = p?.layout ?? 'compact'
  const subtotals = p?.subtotals ?? (layout === 'tabular' ? 'bottom' : 'top')
  const rg = p?.rowGrandTotals !== false
  const cg = p?.colGrandTotals !== false
  const grand = rg && cg ? 'both' : rg ? 'columns' : cg ? 'rows' : 'off'
  const chk = (label: string, command: string, arg: unknown, checked: boolean): MenuItem => ({ label, command, arg, checked })
  return (
    <>
      <RGroup label="PivotTable" icon={Table2}>
        <RStack>
          <span className="pv-ribbon-name" title="PivotTable Name">{p?.name ?? ''}</span>
          <RButton icon={ListTree} label="Field List" command="pivot.fieldList" active={!hidden} showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Data" icon={Database}>
        <RButton icon={RefreshCw} label="Refresh" command="pivot.refresh" large title="Refresh (Alt+F5)" />
        <RButton icon={ArrowLeftRight} label="Change Data Source" command="pivot.changeSource" large />
      </RGroup>
      <RGroup label="Actions" icon={MousePointerClick}>
        <RStack>
          <RButton icon={MousePointerClick} label="Select" command="pivot.select" showLabel title="Select Entire PivotTable" />
          <RButton icon={Trash2} label="Clear" command="pivot.delete" showLabel title="Clear (delete) the PivotTable" />
        </RStack>
      </RGroup>
      <RGroup label="Layout" icon={LayoutList}>
        <RDropdown icon={Sigma} label="Subtotals" large items={() => [chk('Do Not Show Subtotals', 'pivot.subtotals', 'none', subtotals === 'none'), chk('Show all Subtotals at Bottom of Group', 'pivot.subtotals', 'bottom', subtotals === 'bottom'), chk('Show all Subtotals at Top of Group', 'pivot.subtotals', 'top', subtotals === 'top')]} />
        <RDropdown icon={Grid2x2} label="Grand Totals" large items={() => [chk('Off for Rows and Columns', 'pivot.grandTotals', 'off', grand === 'off'), chk('On for Rows and Columns', 'pivot.grandTotals', 'both', grand === 'both'), chk('On for Rows Only', 'pivot.grandTotals', 'rows', grand === 'rows'), chk('On for Columns Only', 'pivot.grandTotals', 'columns', grand === 'columns')]} />
        <RDropdown icon={LayoutList} label="Report Layout" large items={() => [chk('Show in Compact Form', 'pivot.layout', 'compact', layout === 'compact'), chk('Show in Tabular Form', 'pivot.layout', 'tabular', layout === 'tabular')]} />
      </RGroup>
      <RGroup label="Options" icon={Wand2}>
        <label className="rb-check" title="Recalculate this PivotTable whenever its source data changes">
          <input type="checkbox" checked={!!p?.autoRefresh} onChange={() => run('pivot.autoRefresh')} /> Refresh on change
        </label>
      </RGroup>
    </>
  )
}

/** Body for the contextual tab, or null when `tab` is not ours. */
export function PivotTabBody({ tab }: { tab: TabId }): React.JSX.Element | null {
  return tab === 'pivotAnalyze' ? <PivotAnalyzeTab /> : null
}

/** "PivotTable Analyze" tab button at the end of the tab row while a pivot cell is active. */
export function PivotContextualTab({ tab, collapsed }: { tab: TabId; collapsed: boolean }): React.JSX.Element | null {
  const p = useActivePivot()
  const on = tab === 'pivotAnalyze'
  useEffect(() => {
    if (on && !p) useUi.getState().set({ ribbonTab: 'insert' })
  }, [on, p])
  if (!p) return null
  return (
    <button
      role="tab"
      aria-selected={on}
      className={`ribbon-tab contextual ${on ? 'active' : ''}`}
      onClick={() => useUi.getState().set({ ribbonTab: 'pivotAnalyze', ribbonCollapsed: false })}
      onDoubleClick={() => useUi.getState().set({ ribbonCollapsed: !collapsed })}
    >
      PivotTable Analyze
    </button>
  )
}
