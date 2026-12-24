/** The Create Sparklines dialog (charts: charts/ChartDialog.tsx). */
import { useState } from 'react'
import { formatRange, parseSheetRange } from '@core/model/address'
import type { SparklineType } from '@core/model/types'
import { sparklinesCmd } from '../host/cmd'
const { addSparklines } = sparklinesCmd
import { Modal, Field } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import '../charts/charts.css'

const SPARK_LABELS: Record<SparklineType, string> = { line: 'Line', column: 'Column', winLoss: 'Win/Loss' }

export function SparklineDialog({ sparkType }: { sparkType: SparklineType }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  const r = sel.ranges[sel.ranges.length - 1]
  const multi = r.start.row !== r.end.row || r.start.col !== r.end.col
  const [data, setData] = useState(multi ? formatRange(r) : '')
  const [location, setLocation] = useState(() => {
    if (!multi) return formatRange({ start: sel.active, end: sel.active })
    const rows = r.end.row - r.start.row + 1
    // One sparkline per row, in the column right of the data (Excel users' usual layout).
    return rows > 1 || r.start.col !== r.end.col
      ? formatRange({ start: { row: r.start.row, col: r.end.col + 1 }, end: { row: r.end.row, col: r.end.col + 1 } })
      : formatRange({ start: { row: r.start.row, col: r.end.col + 1 }, end: { row: r.start.row, col: r.end.col + 1 } })
  })
  const [type, setType] = useState<SparklineType>(sparkType)
  const [error, setError] = useState<string | null>(null)
  return (
    <Modal
      title="Create Sparklines"
      width={380}
      onOk={() => {
        const loc = parseSheetRange(location.replace(/^=/, ''))
        if (!loc || (loc.sheet && wb.getSheetByName(loc.sheet)?.id !== sheetId)) {
          setError('The location reference is not valid. Choose cells on this sheet.')
          return false
        }
        try {
          addSparklines(wb, sheetId, type, data, loc.range)
          // Like Excel: select the new sparklines and show the Sparkline tab.
          useDoc.getState().setSelection({ active: loc.range.start, ranges: [loc.range] })
          useUi.getState().set({ ribbonTab: 'sparkline' })
        } catch (e) {
          setError(e instanceof Error ? e.message : String(e))
          return false
        }
      }}
    >
      <div className="spark-dialog">
        <Field label="Type:">
          <select value={type} onChange={(e) => setType(e.target.value as SparklineType)}>
            {(Object.keys(SPARK_LABELS) as SparklineType[]).map((t) => (
              <option key={t} value={t}>{SPARK_LABELS[t]}</option>
            ))}
          </select>
        </Field>
        <Field label="Data range:">
          <input autoFocus value={data} onChange={(e) => setData(e.target.value)} placeholder="A2:L5" />
        </Field>
        <Field label="Location range:">
          <input value={location} onChange={(e) => setLocation(e.target.value)} placeholder="M2:M5" />
        </Field>
        {error && <div className="chart-error">{error}</div>}
      </div>
    </Modal>
  )
}
