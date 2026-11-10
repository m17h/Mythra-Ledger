/**
 * Status bar: mode indicator, selection statistics, zoom slider.
 */
import { useMemo } from 'react'
import { Minus, Plus } from 'lucide-react'
import { cellKey } from '@core/model/address'
import { formatCellValue } from '@core/format'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { run } from '../commands/registry'
import { setZoom } from '../commands/actions'
import { canPoint } from '../editing/session'

export function StatusBar(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  const version = useDoc((s) => s.version)
  const editing = useUi((s) => s.editing)
  const calculating = useUi((s) => s.calculating)
  const clip = useUi((s) => s.clip)
  const painter = useUi((s) => s.painter)
  const sheet = wb.getSheet(sheetId)!
  const zoom = sheet.props.zoom

  const stats = useMemo(() => {
    let sum = 0
    let count = 0
    let numCount = 0
    let min = Infinity
    let max = -Infinity
    const seen = sel.ranges.length > 1 ? new Set<number>() : null
    for (const r of sel.ranges) {
      for (const [a, c] of sheet.cellsInRange(r)) {
        if (seen) {
          const k = cellKey(a.row, a.col)
          if (seen.has(k)) continue
          seen.add(k)
        }
        if (sheet.hiddenRows.has(a.row) || sheet.hiddenCols.has(a.col)) continue
        const v = c.value
        if (v === null || v === '') continue
        count++
        if (typeof v === 'number') {
          numCount++
          sum += v
          if (v < min) min = v
          if (v > max) max = v
        }
      }
    }
    return { sum, count, numCount, min, max }
  }, [sel, sheet, version])

  const fmt = wb.styles.get(sheet.styleIdAt(sel.active.row, sel.active.col)).numberFormat
  const show = (n: number) => formatCellValue(Math.round(n * 1e10) / 1e10, fmt && fmt !== '@' ? fmt : 'General').text
  const mode = editing ? (canPoint(editing) ? 'Point' : editing.mode === 'enter' ? 'Enter' : 'Edit') : 'Ready'
  const multi = stats.count > 1

  return (
    <div className="status-bar" role="status">
      <span className="status-mode">{calculating ? 'Calculating…' : mode}</span>
      {clip && !editing && <span className="status-hint">{clip.cut ? 'Select destination and press Enter or choose Paste' : 'Select destination and press Enter or choose Paste'}</span>}
      {painter && <span className="status-hint">Format Painter: click a cell to apply formatting</span>}
      {sheet.props.protection?.enabled && <span className="status-hint">Protected</span>}
      {wb.props.calcMode === 'manual' && <span className="status-hint">Manual calculation</span>}
      <span className="status-spacer" />
      {multi && stats.numCount > 0 && <span className="status-stat">Average: {show(stats.sum / stats.numCount)}</span>}
      {multi && <span className="status-stat">Count: {stats.count}</span>}
      {multi && stats.numCount > 0 && <span className="status-stat">Sum: {show(stats.sum)}</span>}
      {multi && stats.numCount > 1 && <span className="status-stat status-extra">Min: {show(stats.min)}</span>}
      {multi && stats.numCount > 1 && <span className="status-stat status-extra">Max: {show(stats.max)}</span>}
      <div className="zoom-control">
        <button className="icon-btn" aria-label="Zoom out" onClick={() => run('view.zoomOut')}>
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
        <button className="icon-btn" aria-label="Zoom in" onClick={() => run('view.zoomIn')}>
          <Plus size={12} />
        </button>
        <button className="zoom-pct" aria-label="Reset zoom" onClick={() => run('view.zoomReset')}>
          {Math.round(zoom * 100)}%
        </button>
      </div>
    </div>
  )
}
