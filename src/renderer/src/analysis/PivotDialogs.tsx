/**
 * Insert › PivotTable ("Create PivotTable" / "Change PivotTable Data Source") and
 * "Value Field Settings" dialogs.
 */
import { localCode, typedCode } from '@core/locale/formulaText'
import { regionalFormats } from '../format/numfmt'
import { useMemo, useState } from 'react'
import { formatRange, parseSheetRange, quoteSheetName, type RangeAddress } from '@core/model/address'
import { chartsCmd, cmd } from '../host/cmd'
import { newId } from '@core/model/workbook'
import { useObjects } from '../objects/state'
import { useCharts } from '../charts/state'
import { after, docCall, docQuery, type Maybe } from '../host/route'
import type * as cmdTypes from '@core/commands'
import { AGG_LABELS, valueFieldName } from '@core/pivot/compute'
import type { PivotFieldInfo } from '@core/commands'
import { DEFAULT_PIVOT_STYLE } from '@core/pivot/styles'
import type { PivotAggregation, PivotDef, PivotShowAs, PivotValueField } from '@core/pivot/types'
import { findTable } from '@core/model/tables'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { selectRange } from '../commands/nav'
import { useDocValue } from '../host/useDocValue'
import { useAnalysis } from './analysisActions'
import { changePivot, editPivot, fieldsOf, rememberPivot } from './pivotCalls'
import { SHOW_AS } from './logic'
import './analysis.css'

function refText(sheetName: string, r: RangeAddress): string {
  const abs = formatRange(r).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
  return `${quoteSheetName(sheetName)}!${abs}`
}

/** Source range for a new pivot: the table under the active cell, else the current region. */
function defaultSource(): Maybe<string> {
  const doc = useDoc.getState()
  const sheet = doc.workbook.getSheet(doc.activeSheetId)!
  const a = doc.selection.active
  const t = sheet.props.tables.find((x) => a.row >= x.range.start.row && a.row <= x.range.end.row && a.col >= x.range.start.col && a.col <= x.range.end.col)
  if (t) return t.name
  // Asked where the document lives: this window may hold only part of the data.
  return after(docQuery<RangeAddress | null>('dataRegion'), (r) => (r ? refText(sheet.name, r) : ''))
}

/** A source as typed: a table or defined name, else a range. */
function parseSource(text: string): PivotDef['source'] | null {
  const name = text.trim().replace(/^=/, '')
  const wb = useDoc.getState().workbook
  const hit = findTable(wb, name)
  if (hit) return { sheetId: hit.sheet.id, range: hit.table.range, table: hit.table.id }
  if (wb.names.some((n) => n.name.toLowerCase() === name.toLowerCase())) {
    const src = cmd.resolvePivotSource(wb, { sheetId: wb.sheets[0].id, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, name })
    return src.broken ? null : src
  }
  return parseRef(text)
}
/** How a source is written in the dialog. */
function sourceText(source: PivotDef['source']): string {
  const wb = useDoc.getState().workbook
  if (source.table !== undefined) return findTable(wb, source.table)?.table.name ?? ''
  return source.name ?? refText(wb.getSheet(source.sheetId)?.name ?? '', source.range)
}

function parseRef(text: string): { sheetId: string; range: RangeAddress } | null {
  const p = parseSheetRange(text.trim().replace(/^=/, '').replace(/\$/g, ''))
  if (!p) return null
  const doc = useDoc.getState()
  const sheet = p.sheet ? doc.workbook.getSheetByName(p.sheet) : doc.workbook.getSheet(doc.activeSheetId)
  return sheet ? { sheetId: sheet.id, range: p.range } : null
}

export function PivotCreateDialog({ pivotId, chart }: { pivotId?: string; chart?: boolean }): React.JSX.Element {
  const editing = pivotId ? cmd.findPivot(useDoc.getState().workbook, pivotId) : null
  const { value: guess, pending } = useDocValue(() => (editing ? sourceText(editing.pivot.source) : defaultSource()), [], '')
  const [typed, setSource] = useState<string | null>(null)
  const source = typed ?? guess
  const [where, setWhere] = useState<'new' | 'existing'>('new')
  const [location, setLocation] = useState('')
  const [error, setError] = useState('')
  const ok = async (): Promise<void> => {
    const ui = useUi.getState()
    const wb = useDoc.getState().workbook
    const src = parseSource(typed === null && pending ? await defaultSource() : source)
    if (!src) return setError('The reference isn’t valid. Type a range of data with column headings, a table name or a defined name.')
    if (editing) {
      rememberPivot(editing.sheetId, editing.pivot.id)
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
    const input: cmdTypes.CreatePivotInput = { source: src, style: DEFAULT_PIVOT_STYLE, newSheet: !dest, sheetId: dest?.sheetId, location: dest?.location }
    try {
      await docCall(wb, 'cmd', 'readPivotSource', cmd.readPivotSource, [src], true)
    } catch (e) {
      return setError(e instanceof Error ? e.message : String(e))
    }
    closeDialog()
    if (dest) {
      const probe = { id: '', name: '', source: src, style: DEFAULT_PIVOT_STYLE, location: dest.location, rows: [], cols: [], values: [], filters: [] }
      if (await docCall(wb, 'cmd', 'pivotConflicts', cmd.pivotConflicts, [dest.sheetId, probe], true)) {
        const b = await ui.showMessage('Mythra Ledger', 'There’s already data in the destination. Do you want to replace it?', ['OK', 'Cancel'])
        if (b !== 'OK') return
        input.force = true
      }
    }
    try {
      const chartId = newId('chart')
      const made = chart ? await docCall(wb, 'charts', 'createPivotChart', chartsCmd.createPivotChart, [input, { id: chartId }]) : await docCall(wb, 'cmd', 'createPivot', cmd.createPivot, [input])
      rememberPivot(made.sheetId, made.pivot.id)
      useDoc.getState().setActiveSheet(made.sheetId)
      const at = made.pivot.location
      selectRange({ start: at, end: at }, at)
      useAnalysis.setState({ fieldListHidden: false })
      useUi.getState().set({ ribbonTab: 'pivotAnalyze' })
      if (chart) {
        // The field list shows first: the chart is empty without fields.
        useCharts.setState({ pane: false })
        useObjects.getState().select({ sheetId: made.sheetId, id: chartId, kind: 'chart' })
      }
    } catch (e) {
      void ui.showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <Modal
      title={editing ? 'Change PivotTable Data Source' : chart ? 'Create PivotChart' : 'Create PivotTable'}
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
            <div className="pv-section">Choose where you want the PivotTable {chart ? 'and its chart ' : ''}to be placed</div>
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
const US_FORMATS: [string, string][] = [['', 'General'], ['#,##0', 'Number (1,234)'], ['#,##0.00', 'Number (1,234.56)'], ['"$"#,##0.00', 'Currency ($1,234.56)'], ['0.00%', 'Percentage (12.34%)'], ['0', 'Whole number'], ['yyyy-mm-dd', 'Date (2024-03-14)'], ['0.00E+00', 'Scientific (1.23E+03)']]
type BaseItem = NonNullable<PivotValueField['baseItem']>
const itemKey = (b: BaseItem | undefined) => (!b ? 'rel:previous' : 'rel' in b ? `rel:${b.rel}` : `item:${b.item}`)

export function PivotValueFieldDialog({ sheetId, pivotId, index, showAs: wanted }: { sheetId: string; pivotId: string; index: number; showAs?: string }): React.JSX.Element {
  const wb = useDoc.getState().workbook
  const pivot = useMemo(() => wb.getSheet(sheetId)?.props.pivots?.find((p) => p.id === pivotId), [wb, sheetId, pivotId])
  const vf = pivot?.values[index]
  const [agg, setAgg] = useState<PivotAggregation>(vf?.agg ?? 'sum')
  const [name, setName] = useState(vf?.name ?? '')
  const [showAs, setShowAs] = useState<PivotShowAs>((wanted as PivotShowAs) ?? vf?.showAs ?? 'normal')
  const axis = pivot ? [...pivot.rows, ...pivot.cols].map((f) => f.field) : []
  const [baseField, setBaseField] = useState(vf?.baseField ?? axis[0] ?? '')
  const [base, setBase] = useState(itemKey(vf?.baseItem))
  const [fmt, setFmt] = useState(vf?.numberFormat ?? '')
  const [typed, setTyped] = useState<string | null>(null)
  const [custom, setCustom] = useState(!regionalFormats(US_FORMATS).some(([f]) => f === (vf?.numberFormat ?? '')))
  const [tab, setTab] = useState<'summarize' | 'show'>(wanted ? 'show' : 'summarize')
  const { value: fields } = useDocValue(() => {
    try {
      const r = pivot && !pivot.readOnly && baseField ? fieldsOf(pivot, [baseField]) : []
      return r instanceof Promise ? r.catch(() => []) : r
    } catch {
      return []
    }
  }, [pivot, baseField], [] as PivotFieldInfo[])
  if (!pivot || !vf) {
    return (
      <Modal title="Value Field Settings">
        <p>The value field no longer exists.</p>
      </Modal>
    )
  }
  const autoName = valueFieldName({ ...vf, agg, name: undefined })
  const needs = SHOW_AS.find((x) => x[0] === showAs)?.[2]
  const items = fields.find((f) => f.name.toLowerCase() === baseField.toLowerCase())?.items ?? []
  const lost = needs && !axis.some((x) => x.toLowerCase() === baseField.toLowerCase())
  return (
    <Modal
      title="Value Field Settings"
      width={440}
      onOk={() => {
        if (lost) return false
        const own = name.trim() && name.trim() !== autoName ? name.trim() : undefined
        const baseItem: BaseItem = base.startsWith('item:') ? { item: base.slice(5) } : { rel: base === 'rel:next' ? 'next' : 'previous' }
        const values = pivot.values.map((v, i): PivotValueField => (i === index ? { field: v.field, agg, ...(own ? { name: own } : {}), ...(showAs !== 'normal' ? { showAs } : {}), ...(needs ? { baseField } : {}), ...(needs === 'item' ? { baseItem } : {}), ...(fmt ? { numberFormat: fmt } : {}) } : v))
        rememberPivot(sheetId, pivotId)
        void editPivot([{ op: 'set', patch: { values } }], 'Value Field Settings', { sheetId, pivot })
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
          <>
            <Field label="Show values as:">
              <select value={showAs} onChange={(e) => setShowAs(e.target.value as PivotShowAs)}>
                {SHOW_AS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}
              </select>
            </Field>
            <div className="pv-two">
              <div>
                <div className="pv-section">Base field:</div>
                <div className="list-box pv-base" role="listbox" aria-label="Base field" aria-disabled={!needs}>
                  {axis.map((x) => <div key={x} role="option" aria-selected={!!needs && x === baseField} className={`list-item ${needs && x === baseField ? 'active' : ''}`} onClick={() => { setBaseField(x); setBase('rel:previous') }}>{x}</div>)}
                </div>
              </div>
              <div>
                <div className="pv-section">Base item:</div>
                <div className="list-box pv-base" role="listbox" aria-label="Base item" aria-disabled={needs !== 'item'}>
                  {[['rel:previous', '(previous)'], ['rel:next', '(next)'], ...items.map((x) => [`item:${x.label}`, x.text])].map(([k, l]) => <div key={k} role="option" aria-selected={needs === 'item' && k === base} className={`list-item ${needs === 'item' && k === base ? 'active' : ''}`} onClick={() => setBase(k)}>{l}</div>)}
                </div>
              </div>
            </div>
            {lost && <div className="error-text" role="alert">{axis.length ? 'Choose a base field.' : 'Add a field to Rows or Columns first.'}</div>}
          </>
        )}
        <Field label="Number Format:">
          <select value={custom ? '__custom' : fmt} onChange={(e) => { if (e.target.value === '__custom') setCustom(true); else { setCustom(false); setTyped(null); setFmt(e.target.value) } }}>
            {regionalFormats(US_FORMATS).map(([f, l]) => <option key={f} value={f}>{l}</option>)}
            <option value="__custom">Custom…</option>
          </select>
        </Field>
        {custom && <Field label="Format code:"><input className="mono" value={typed ?? localCode(fmt)} onChange={(e) => { setTyped(e.target.value); setFmt(typedCode(e.target.value)) }} spellCheck={false} placeholder={localCode('#,##0.00;[Red]-#,##0.00')} /></Field>}
      </div>
    </Modal>
  )
}
