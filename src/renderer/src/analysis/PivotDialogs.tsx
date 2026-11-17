/**
 * Insert › PivotTable ("Create PivotTable" / "Change PivotTable Data Source") and
 * "Value Field Settings" dialogs.
 */
import { useMemo, useState } from 'react'
import { formatRange, parseSheetRange, quoteSheetName, type RangeAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import { docCall } from '../host/route'
import type * as cmdTypes from '@core/commands'
import { AGG_LABELS, valueFieldName } from '@core/pivot/compute'
import type { PivotAggregation, PivotShowAs } from '@core/pivot/types'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { dataRegion } from '../commands/actions'
import { selectRange } from '../commands/nav'
import { changePivot, rememberPivot, useAnalysis } from './analysisActions'
import './analysis.css'

function refText(sheetName: string, r: RangeAddress): string {
  const abs = formatRange(r).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
  return `${quoteSheetName(sheetName)}!${abs}`
}

/** Source range for a new pivot: the table under the active cell, else the current region. */
function defaultSource(): string {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId)!
  const a = doc.selection.active
  const t = sheet.props.tables.find((x) => a.row >= x.range.start.row && a.row <= x.range.end.row && a.col >= x.range.start.col && a.col <= x.range.end.col)
  if (t) return refText(sheet.name, t.range)
  const sel = doc.selection.ranges[doc.selection.ranges.length - 1]
  const multi = sel && (sel.start.row !== sel.end.row || sel.start.col !== sel.end.col)
  const r = multi ? sel : dataRegion()
  return r ? refText(sheet.name, r) : ''
}

function parseRef(text: string): { sheetId: string; range: RangeAddress } | null {
  const p = parseSheetRange(text.trim().replace(/^=/, '').replace(/\$/g, ''))
  if (!p) return null
  const doc = useDoc.getState()
  const sheet = p.sheet ? doc.workbook.getSheetByName(p.sheet) : doc.workbook.getSheet(doc.activeSheetId)
  return sheet ? { sheetId: sheet.id, range: p.range } : null
}

export function PivotCreateDialog({ pivotId }: { pivotId?: string }): React.JSX.Element {
  const editing = pivotId ? cmd.findPivot(useDoc.getState().workbook, pivotId) : null
  const [source, setSource] = useState(() => {
    if (!editing) return defaultSource()
    const wb = useDoc.getState().workbook
    return refText(wb.getSheet(editing.pivot.source.sheetId)?.name ?? '', editing.pivot.source.range)
  })
  const [where, setWhere] = useState<'new' | 'existing'>('new')
  const [location, setLocation] = useState('')
  const [error, setError] = useState('')
  const ok = async (): Promise<void> => {
    const ui = useUi.getState()
    const wb = useDoc.getState().workbook
    const src = parseRef(source)
    if (!src) return setError('The reference isn’t valid. Select a range of data with column headings.')
    if (editing) {
      closeDialog()
      await changePivot({ source: src }, 'Change Data Source')
      return
    }
    let dest: { sheetId: string; location: { row: number; col: number } } | null = null
    if (where === 'existing') {
      const d = parseRef(location || formatRange(useDoc.getState().selection.ranges[0]))
      if (!d) return setError('Destination reference is not valid.')
      dest = { sheetId: d.sheetId, location: d.range.start }
    }
    const input: cmdTypes.CreatePivotInput = { source: src, newSheet: !dest, sheetId: dest?.sheetId, location: dest?.location }
    try {
      await docCall(wb, 'cmd', 'readPivotSource', cmd.readPivotSource, [src], true)
    } catch (e) {
      return setError(e instanceof Error ? e.message : String(e))
    }
    closeDialog()
    if (dest) {
      const probe = { id: '', name: '', source: src, location: dest.location, rows: [], cols: [], values: [], filters: [] }
      if (await docCall(wb, 'cmd', 'pivotConflicts', cmd.pivotConflicts, [dest.sheetId, probe], true)) {
        const b = await ui.showMessage('Mythra Ledger', 'There’s already data in the destination. Do you want to replace it?', ['OK', 'Cancel'])
        if (b !== 'OK') return
        input.force = true
      }
    }
    try {
      const made = await docCall(wb, 'cmd', 'createPivot', cmd.createPivot, [input])
      rememberPivot(made.sheetId, made.pivot.id)
      useDoc.getState().setActiveSheet(made.sheetId)
      const at = made.pivot.location
      selectRange({ start: at, end: at }, at)
      useAnalysis.setState({ fieldListHidden: false })
      useUi.getState().set({ ribbonTab: 'pivotAnalyze' })
    } catch (e) {
      void ui.showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <Modal
      title={editing ? 'Change PivotTable Data Source' : 'Create PivotTable'}
      width={470}
      onOk={() => {
        void ok()
        return false
      }}
    >
      <div className="pv-create">
        <div className="pv-section">{editing ? 'Choose the data that you want to analyze' : 'Choose the data that you want to analyze'}</div>
        <Field label="Table/Range:">
          <input autoFocus value={source} onChange={(e) => setSource(e.target.value)} className="mono" spellCheck={false} />
        </Field>
        {!editing && (
          <>
            <div className="pv-section">Choose where you want the PivotTable to be placed</div>
            <label className="check">
              <input type="radio" name="pv-where" checked={where === 'new'} onChange={() => setWhere('new')} /> New Worksheet
            </label>
            <label className="check">
              <input type="radio" name="pv-where" checked={where === 'existing'} onChange={() => setWhere('existing')} /> Existing Worksheet
            </label>
            <Field label="Location:">
              <input value={location} disabled={where !== 'existing'} onChange={(e) => setLocation(e.target.value)} className="mono" placeholder="e.g. Sheet1!$H$3" spellCheck={false} />
            </Field>
          </>
        )}
        {error && <div className="error-text" role="alert">{error}</div>}
      </div>
    </Modal>
  )
}

const AGGS: PivotAggregation[] = ['sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdev', 'stdevp', 'var', 'varp']
const AGG_TEXT: Record<PivotAggregation, string> = { ...AGG_LABELS, countNumbers: 'Count Numbers' }
const SHOW_AS: [PivotShowAs, string][] = [
  ['normal', 'No Calculation'],
  ['percentOfGrandTotal', '% of Grand Total'],
  ['percentOfColumnTotal', '% of Column Total'],
  ['percentOfRowTotal', '% of Row Total'],
  ['percentOfParentRowTotal', '% of Parent Row Total'],
  ['percentOfParentColumnTotal', '% of Parent Column Total']
]
const FORMATS: [string, string][] = [['', 'General'], ['#,##0', 'Number (1,234)'], ['#,##0.00', 'Number (1,234.56)'], ['"$"#,##0.00', 'Currency ($1,234.56)'], ['0.00%', 'Percentage (12.34%)'], ['0', 'Whole number']]

export function PivotValueFieldDialog({ sheetId, pivotId, index }: { sheetId: string; pivotId: string; index: number }): React.JSX.Element {
  const wb = useDoc.getState().workbook
  const pivot = useMemo(() => wb.getSheet(sheetId)?.props.pivots?.find((p) => p.id === pivotId), [wb, sheetId, pivotId])
  const vf = pivot?.values[index]
  const [agg, setAgg] = useState<PivotAggregation>(vf?.agg ?? 'sum')
  const [name, setName] = useState(vf?.name ?? '')
  const [showAs, setShowAs] = useState<PivotShowAs>(vf?.showAs ?? 'normal')
  const [fmt, setFmt] = useState(vf?.numberFormat ?? '')
  const [tab, setTab] = useState<'summarize' | 'show'>('summarize')
  if (!pivot || !vf) {
    return (
      <Modal title="Value Field Settings">
        <p>The value field no longer exists.</p>
      </Modal>
    )
  }
  const autoName = valueFieldName({ ...vf, agg, name: undefined })
  return (
    <Modal
      title="Value Field Settings"
      width={420}
      onOk={() => {
        const custom = name.trim() && name.trim() !== autoName ? name.trim() : undefined
        const values = pivot.values.map((v, i) => (i === index ? { field: v.field, agg, ...(custom ? { name: custom } : {}), ...(showAs !== 'normal' ? { showAs } : {}), ...(fmt ? { numberFormat: fmt } : {}) } : v))
        rememberPivot(sheetId, pivotId)
        void changePivot({ values }, 'Value Field Settings')
      }}
    >
      <div className="pv-vfs">
        <div className="muted">Source Name: <b>{vf.field}</b></div>
        <Field label="Custom Name:">
          <input autoFocus value={name || autoName} onChange={(e) => setName(e.target.value)} />
        </Field>
        <div className="pv-tabs" role="tablist">
          <button role="tab" aria-selected={tab === 'summarize'} className={`pv-tab ${tab === 'summarize' ? 'active' : ''}`} onClick={() => setTab('summarize')}>Summarize Values By</button>
          <button role="tab" aria-selected={tab === 'show'} className={`pv-tab ${tab === 'show' ? 'active' : ''}`} onClick={() => setTab('show')}>Show Values As</button>
        </div>
        {tab === 'summarize' ? (
          <>
            <div className="small muted">Choose the type of calculation that you want to use to summarize data from the selected field</div>
            <div className="list-box pv-agg-list" role="listbox" aria-label="Summarize value field by">
              {AGGS.map((a) => (
                <div key={a} role="option" aria-selected={agg === a} className={`list-item ${agg === a ? 'active' : ''}`} onClick={() => { if (!name || name === autoName) setName(''); setAgg(a) }}>
                  {AGG_TEXT[a]}
                </div>
              ))}
            </div>
          </>
        ) : (
          <Field label="Show values as:">
            <select value={showAs} onChange={(e) => setShowAs(e.target.value as PivotShowAs)}>
              {SHOW_AS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}
            </select>
          </Field>
        )}
        <Field label="Number Format:">
          <select value={FORMATS.some(([f]) => f === fmt) ? fmt : '__custom'} onChange={(e) => e.target.value !== '__custom' && setFmt(e.target.value)}>
            {FORMATS.map(([f, l]) => <option key={f} value={f}>{l}</option>)}
            {!FORMATS.some(([f]) => f === fmt) && <option value="__custom">{fmt}</option>}
          </select>
        </Field>
      </div>
    </Modal>
  )
}
