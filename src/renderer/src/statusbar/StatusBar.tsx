/**
 * Status bar: mode indicator, selection statistics, zoom slider.
 */
import { useShallow } from 'zustand/react/shallow'
import { selectedSheet } from '../state/selectors'
import { FileText, Minus, Plus, Rows3, SeparatorHorizontal } from 'lucide-react'
import { formatCellValue } from '@core/format'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { run } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { setZoom } from '../commands/actions'
import { canPoint } from '../editing/session'
import { cellRefText, useAudit } from '../audit/state'
import '../audit/audit.css'
import { pageOfCell } from '@core/print/pageGrid'
import { pagePreviewOf } from '../print/pageBreaks'
import { useSelectionStats } from './selectionStats'

const VIEWS = [[undefined, 'Normal', 'view.normal', Rows3], ['pageLayout', 'Page Layout', 'view.pageLayout', FileText], ['pageBreakPreview', 'Page Break Preview', 'view.pageBreaks', SeparatorHorizontal]] as const

/** The page the active cell prints on. */
function PageHint(): React.JSX.Element | null {
  const place = useDoc(useShallow((s) => { const a = s.selection.active; return pageOfCell(pagePreviewOf(selectedSheet(s), s.version).layout, a.row, a.col) }))
  return place && <span className="status-hint">{`Page ${place.index + 1} of ${place.count}`}</span>
}

export function StatusBar(): React.JSX.Element {
  const { zoom, view, chart, protectedSheet, manual, fmt } = useDoc(useShallow((s) => {
    const sheet = selectedSheet(s), a = s.selection.active
    return { zoom: sheet.props.zoom, view: sheet.props.view, chart: !!sheet.props.chartSheet, protectedSheet: !!sheet.props.protection?.enabled,
      manual: s.workbook.props.calcMode === 'manual', fmt: s.workbook.styles.get(sheet.styleIdAt(a.row, a.col)).numberFormat }
  }))
  const multiple = useDoc((s) => s.selection.ranges.length > 1 || s.selection.ranges.some(r => r.start.row !== r.end.row || r.start.col !== r.end.col))
  const mode = useUi((s) => s.editing ? (canPoint(s.editing) ? 'Point' : s.editing.mode === 'enter' ? 'Enter' : 'Edit') : 'Ready')
  const editing = mode !== 'Ready'
  const calculating = useUi((s) => s.calculating)
  const clip = useUi((s) => !!s.clip)
  const painter = useUi((s) => !!s.painter)
  /** Transient app status: AutoRecover saves, print preparation progress. */
  const status = useUi((s) => s.status)

  return (
    <div className="status-bar" role="status">
      <span className="status-mode">{calculating ? 'Calculating…' : mode}</span>
      {clip && !editing && <span className="status-hint">Select destination and press Enter or choose Paste</span>}
      {painter && <span className="status-hint">Format Painter: click a cell to apply formatting</span>}
      {status && <span className="status-hint">{status}</span>}
      {protectedSheet && <span className="status-hint">Protected</span>}
      <CircularHint />
      {view && !chart && <PageHint />}
      {manual && <span className="status-hint">Manual calculation</span>}
      <span className="status-spacer" />
      {multiple && <SelectionSummary fmt={fmt} />}
      {!chart && <div className="status-views" role="group" aria-label="Workbook views">
        {VIEWS.map(([id, label, command, Icon]) => (
          <button key={command} className="icon-btn" aria-label={label} title={label} aria-pressed={view === id} disabled={editing} onClick={() => { if (view !== id) run(command); focusGrid() }}><Icon size={13} /></button>
        ))}
      </div>}
      <div className="zoom-control">
        <button className="icon-btn" aria-label="Zoom out" title="Zoom out" onClick={() => run('view.zoomOut')}>
          <Minus size={12} />
        </button>
        <input
          type="range"
          aria-label="Zoom"
          min={10}
          max={400}
          step={5}
          value={Math.round(zoom * 100)}
          onChange={(e) => setZoom(Number(e.target.value) / 100)}
        />
        <button className="icon-btn" aria-label="Zoom in" title="Zoom in" onClick={() => run('view.zoomIn')}>
          <Plus size={12} />
        </button>
        <button className="zoom-pct" aria-label="Reset zoom" onClick={() => run('view.zoomReset')}>
          {Math.round(zoom * 100)}%
        </button>
      </div>
    </div>
  )
}

/** Excel's hint while there are circular references; a click goes to the cell. */
function CircularHint(): React.JSX.Element | null {
  const list = useAudit((s) => s.circular)
  const sheetId = useDoc((s) => s.activeSheetId)
  const first = list.find((c) => c.sheetId === sheetId) ?? list[0]
  if (!first) return null
  return <button className="status-circular" title="Go to the circular reference" onClick={() => run('formulas.circular', first)}>Circular References: {cellRefText(first, false)}</button>
}

/** Only the statistics need a document-revision subscription; chrome does not. */
function SelectionSummary({ fmt }: { fmt: string | undefined }): React.JSX.Element | null {
  const sheet = useDoc(selectedSheet)
  const ranges = useDoc(s => s.selection.ranges)
  const revision = useDoc(s => s.version)
  const stats = useSelectionStats(sheet, ranges, revision)
  if (stats.pending) return <span className="status-stat" aria-live="polite">Calculating selection...</span>
  if (stats.count <= 1) return null
  const show = (n: number) => formatCellValue(Math.round(n * 1e10) / 1e10, fmt && fmt !== '@' ? fmt : 'General').text
  return <>
    {stats.numCount > 0 && <span className="status-stat">Average: {show(stats.sum / stats.numCount)}</span>}
    <span className="status-stat">Count: {stats.count}</span>
    {stats.numCount > 0 && <span className="status-stat">Sum: {show(stats.sum)}</span>}
    {stats.numCount > 1 && <span className="status-stat status-extra">Min: {show(stats.min)}</span>}
    {stats.numCount > 1 && <span className="status-stat status-extra">Max: {show(stats.max)}</span>}
  </>
}
